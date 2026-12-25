#include "dualusb.h"
#include "uac1.h"

#include <linux/usbdevice_fs.h>
#include <sys/ioctl.h>
#include <sys/resource.h>
#include <unistd.h>
#include <fcntl.h>
#include <poll.h>

#include <algorithm>
#include <array>
#include <atomic>
#include <cerrno>
#include <chrono>
#include <cmath>
#include <cstdlib>
#include <cstring>
#include <iomanip>
#include <memory>
#include <mutex>
#include <sstream>
#include <stdexcept>
#include <string>
#include <thread>
#include <vector>

namespace dualusb {
namespace {

using Clock = std::chrono::steady_clock;

std::string os_error(const std::string& stage, int code = errno) {
    std::ostringstream s;
    s << stage << ": " << std::strerror(code) << " (errno=" << code << ")";
    if (code == ENOSPC)
        s << ". USB periodic bandwidth reservation failed; this does not mean disk space. "
             "A hub/controller may be unable to reserve both endpoints at their advertised "
             "maximum packet sizes. Inspect USB hub topology, including single-TT versus "
             "multi-TT, or try a different controller/hub.";
    if (code == EACCES || code == EPERM)
        s << ". Android USB permission alone may not permit this operation on the current firmware.";
    if (code == EBUSY)
        s << ". The interface may be owned by Android audio or another USB application. "
             "Stop other audio apps; disable automatic USB audio routing in Developer options "
             "and reconnect both DACs before retrying.";
    return s.str();
}

int copy_text(const std::string& text, char* buffer, int capacity) {
    if (!buffer || capacity <= 0) return -2;
    if (text.size() >= static_cast<size_t>(capacity)) {
        constexpr char message[] = "{\"ok\":false,\"error\":\"Native JSON buffer too small.\"}";
        const size_t count = std::min(sizeof(message) - 1, static_cast<size_t>(capacity - 1));
        std::memcpy(buffer, message, count);
        buffer[count] = 0;
        return -2;
    }
    std::memcpy(buffer, text.c_str(), text.size() + 1);
    return 0;
}

int control(int fd, uint8_t request_type, uint8_t request, uint16_t value,
            uint16_t index, void* data, uint16_t length, int timeout_ms = 1000) {
    usbdevfs_ctrltransfer transfer{};
    transfer.bRequestType = request_type;
    transfer.bRequest = request;
    transfer.wValue = value;
    transfer.wIndex = index;
    transfer.wLength = length;
    transfer.timeout = timeout_ms;
    transfer.data = data;
    return ::ioctl(fd, USBDEVFS_CONTROL, &transfer);
}

std::vector<uint8_t> read_descriptor(int fd, int type, int index, size_t length) {
    if (length > 8192) throw std::runtime_error("Configuration descriptor exceeds the diagnostic's 8192-byte limit.");
    std::vector<uint8_t> bytes(length);
    const int read = control(fd, 0x80, 6, static_cast<uint16_t>((type << 8) | index),
                             0, bytes.data(), static_cast<uint16_t>(length));
    if (read < 0) throw std::runtime_error(os_error("GET_DESCRIPTOR type=" + std::to_string(type)));
    if (read != static_cast<int>(length))
        throw std::runtime_error("GET_DESCRIPTOR returned " + std::to_string(read) +
                                 " bytes; expected " + std::to_string(length) + ".");
    return bytes;
}

struct Description {
    Format format;
    int speed = 0;
    std::vector<uint8_t> device;
    std::vector<uint8_t> configuration;
};

Description inspect(int fd, int rate, Description* raw = nullptr) {
    if (fd < 0) throw std::runtime_error("USB file descriptor is invalid.");
    Description description;
    description.speed = ::ioctl(fd, USBDEVFS_GET_SPEED, 0);
    if (description.speed < 0) throw std::runtime_error(os_error("USBDEVFS_GET_SPEED"));
    description.device = read_descriptor(fd, 1, 0, 18);
    uint8_t active_configuration = 0;
    const int result = control(fd, 0x80, 8, 0, 0, &active_configuration, 1);
    if (result < 0) throw std::runtime_error(os_error("GET_CONFIGURATION"));
    if (result != 1 || active_configuration == 0)
        throw std::runtime_error("USB device has no active configuration; this app will not change configurations.");
    const int count = description.device[17];
    if (count < 1 || count > 8) throw std::runtime_error("Unexpected USB configuration count.");
    for (int index = 0; index < count; ++index) {
        const auto header = read_descriptor(fd, 2, index, 9);
        if (header[0] < 9 || header[1] != 2)
            throw std::runtime_error("Malformed USB configuration header.");
        if (header[5] != active_configuration) continue;
        const size_t length = header[2] | (static_cast<size_t>(header[3]) << 8);
        if (length < 9) throw std::runtime_error("Invalid configuration wTotalLength.");
        description.configuration = read_descriptor(fd, 2, index, length);
        if (raw) *raw = description;
        description.format = select_format(description.device, description.configuration,
                                            description.speed, rate);
        return description;
    }
    throw std::runtime_error("Active USB configuration was not present in the device descriptors.");
}

std::string format_fields(const Description& d) {
    const auto& f = d.format;
    std::ostringstream s;
    s << "\"vid\":" << f.vid << ",\"pid\":" << f.pid
      << ",\"speed\":" << d.speed << ",\"rate\":" << f.rate
      << ",\"configuration\":" << f.configuration
      << ",\"channels\":" << f.channels << ",\"subframe_bytes\":" << f.subframe_bytes
      << ",\"bits\":" << f.bits << ",\"control_interface\":" << f.control_interface
      << ",\"stream_interface\":" << f.stream_interface
      << ",\"alternate_setting\":" << f.alternate_setting
      << ",\"out_endpoint\":" << f.out_endpoint
      << ",\"feedback_endpoint\":" << f.feedback_endpoint
      << ",\"max_packet_bytes\":" << f.max_packet_bytes
      << ",\"feedback_packet_bytes\":" << f.feedback_packet_bytes
      << ",\"rate_control\":" << (f.rate_control ? "true" : "false");
    return s.str();
}

struct Claim {
    unsigned int interface = 0;
    bool detached_driver = false;
    bool owned = false;
};

struct Slot {
    // calloc gives sufficient alignment for usbdevfs_urb and its trailing array.
    struct Free { void operator()(usbdevfs_urb* p) const { std::free(p); } };
    std::unique_ptr<usbdevfs_urb, Free> urb;
    std::vector<uint8_t> buffer;
    bool feedback;
    bool submitted = false;
    uint64_t end_frame = 0;
    explicit Slot(bool input, const Format& format)
        : urb(static_cast<usbdevfs_urb*>(std::calloc(
              1, sizeof(usbdevfs_urb) + kPacketFrames * sizeof(usbdevfs_iso_packet_desc)))),
          buffer(kPacketFrames * (input ? format.feedback_packet_bytes : format.max_packet_bytes)),
          feedback(input) {
        if (!urb) throw std::bad_alloc();
        urb->type = USBDEVFS_URB_TYPE_ISO;
        urb->endpoint = static_cast<unsigned char>(input ? format.feedback_endpoint : format.out_endpoint);
        urb->flags = USBDEVFS_URB_ISO_ASAP;
        urb->buffer = buffer.data();
        urb->number_of_packets = kPacketFrames;
        urb->usercontext = this;
    }
};

enum class State { Running, Stopping, Completed, Error };

class Session {
public:
    Session(int source_fd, const Description& description, int frequency, double dbfs,
            int channel_mask, int duration_ms)
        : description_(description), packet_clock_(description.format.max_packet_bytes /
                                                   description.format.frame_bytes()),
          tone_(description.format, frequency, dbfs, channel_mask, duration_ms),
          duration_ms_(duration_ms) {
        fd_ = ::fcntl(source_fd, F_DUPFD_CLOEXEC, 0);
        if (fd_ < 0) throw std::runtime_error(os_error("Duplicate USB file descriptor"));
        try {
            claims_.reserve(2);
            slots_.reserve(kFeedbackUrbs + kOutputUrbs);
            for (int i = 0; i < kFeedbackUrbs; ++i)
                slots_.push_back(std::make_unique<Slot>(true, description_.format));
            for (int i = 0; i < kOutputUrbs; ++i)
                slots_.push_back(std::make_unique<Slot>(false, description_.format));
        } catch (...) {
            ::close(fd_);
            fd_ = -1;
            throw;
        }
    }

    ~Session() {
        finish();
        // A constructor/configuration failure has not launched any URBs.
        if (fd_ >= 0) cleanup();
        // All Slot allocations survive worker cleanup and final fd close. This
        // also covers a worker failure before managed code closes the original.
    }

    void configure() {
        claim(description_.format.control_interface);
        if (description_.format.stream_interface != description_.format.control_interface)
            claim(description_.format.stream_interface);
        set_alternate(0);
        set_alternate(description_.format.alternate_setting);
        alternate_active_ = true;
        if (description_.format.rate_control) {
            std::array<uint8_t, 3> rate{{0x80, 0xbb, 0x00}}; // 48000, little endian
            const int result = control(fd_, 0x22, 1, 0x0100,
                static_cast<uint16_t>(description_.format.out_endpoint), rate.data(), 3);
            if (result < 0) throw std::runtime_error(os_error("UAC1 SET_CUR sample frequency 48000 Hz"));
            if (result != 3) throw std::runtime_error("UAC1 SET_CUR sample frequency returned a short result.");
            rate.fill(0);
            const int read = control(fd_, 0xa2, 0x81, 0x0100,
                static_cast<uint16_t>(description_.format.out_endpoint), rate.data(), 3);
            if (read == 3) {
                const int actual = rate[0] | (rate[1] << 8) | (rate[2] << 16);
                if (actual != kSampleRate)
                    throw std::runtime_error("DAC sample-frequency readback was " + std::to_string(actual) + " Hz, expected 48000 Hz.");
                setup_notes_ = "Sample frequency set and read back as 48000 Hz. ";
            } else {
                setup_notes_ = "SET_CUR 48000 Hz succeeded; GET_CUR rate readback was unavailable. ";
            }
        } else {
            setup_notes_ = "Descriptor does not advertise endpoint sample-frequency control; using its advertised 48000 Hz format. ";
        }
        setup_notes_ += "Hardware volume/mute are inherited and not modified; successful USB packets do not establish acoustic output level.";
    }

    void launch() {
        started_ = Clock::now();
        worker_ = std::thread([this] { run(); });
    }

    void request_stop() { stop_requested_.store(true, std::memory_order_release); }

    void finish() {
        request_stop();
        if (worker_.joinable()) worker_.join();
    }

    std::string status() const {
        const State state = state_.load(std::memory_order_acquire);
        const char* label = state == State::Running ? "running" :
                            state == State::Stopping ? "stopping" :
                            state == State::Completed ? "completed" : "error";
        std::string error, warning;
        {
            std::lock_guard<std::mutex> guard(message_mutex_);
            error = error_;
            warning = cleanup_warning_;
        }
        const auto now_ms = elapsed_ms_.load(std::memory_order_relaxed);
        const double feedback = feedback_samples_.load(std::memory_order_relaxed);
        std::ostringstream s;
        s << std::setprecision(12)
          << "{\"state\":" << json_escape(label)
          << ",\"running\":" << ((state == State::Running || state == State::Stopping) ? "true" : "false")
          << ",\"completed\":" << (state == State::Completed ? "true" : "false")
          << ",\"error\":" << json_escape(error)
          << ",\"elapsed_ms\":" << now_ms
          << ",\"frames_submitted\":" << frames_submitted_.load()
          << ",\"frames_completed\":" << frames_completed_.load()
          << ",\"packets_completed\":" << packets_completed_.load()
          << ",\"packet_errors\":" << packet_errors_.load()
          << ",\"feedback_updates\":" << feedback_updates_.load()
          << ",\"feedback_rejected\":" << feedback_rejected_.load()
          << ",\"feedback_samples_per_frame\":" << feedback
          << ",\"feedback_hz\":" << feedback * 1000.0
          << ",\"zero_packets\":" << zero_packets_.load()
          << ",\"cleanup_warning\":" << json_escape(warning)
          << ",\"notes\":" << json_escape(setup_notes_)
          << ',' << format_fields(description_) << '}';
        return s.str();
    }

private:
    void claim(int number) {
        Claim c;
        c.interface = static_cast<unsigned int>(number);
        usbdevfs_getdriver driver{};
        driver.interface = c.interface;
        const int get = ::ioctl(fd_, USBDEVFS_GETDRIVER, &driver);
        if (get == 0) {
            if (std::string(driver.driver) != "snd-usb-audio")
                throw std::runtime_error("Audio interface " + std::to_string(number) +
                    " is bound to unexpected kernel driver " + std::string(driver.driver) + ". It was not detached.");
            c.detached_driver = true;
        } else if (errno != ENODATA && errno != ENODEV) {
            throw std::runtime_error(os_error("USBDEVFS_GETDRIVER interface=" + std::to_string(number)));
        }
        usbdevfs_disconnect_claim request{};
        request.interface = c.interface;
        request.flags = USBDEVFS_DISCONNECT_CLAIM_IF_DRIVER;
        std::strncpy(request.driver, "snd-usb-audio", sizeof(request.driver) - 1);
        if (::ioctl(fd_, USBDEVFS_DISCONNECT_CLAIM, &request) < 0)
            throw std::runtime_error(os_error("USBDEVFS_DISCONNECT_CLAIM interface=" + std::to_string(number)));
        c.owned = true;
        claims_.push_back(c);
    }

    void set_alternate(int alternate) {
        usbdevfs_setinterface request{};
        request.interface = static_cast<unsigned int>(description_.format.stream_interface);
        request.altsetting = static_cast<unsigned int>(alternate);
        if (::ioctl(fd_, USBDEVFS_SETINTERFACE, &request) < 0)
            throw std::runtime_error(os_error("USBDEVFS_SETINTERFACE interface=" +
                std::to_string(request.interface) + " alternate=" + std::to_string(alternate) +
                " max_packet=" + std::to_string(description_.format.max_packet_bytes)));
    }

    void prepare(Slot& slot) {
        auto* u = slot.urb.get();
        u->status = 0;
        u->actual_length = 0;
        u->error_count = 0;
        u->start_frame = 0;
        size_t offset = 0;
        for (int i = 0; i < kPacketFrames; ++i) {
            int bytes;
            if (slot.feedback) {
                bytes = description_.format.feedback_packet_bytes;
                std::memset(slot.buffer.data() + offset, 0, static_cast<size_t>(bytes));
            } else {
                const int frames = packet_clock_.next_frames();
                bytes = frames * description_.format.frame_bytes();
                tone_.write_frames(slot.buffer.data() + offset, frames);
            }
            u->iso_frame_desc[i].length = static_cast<unsigned int>(bytes);
            u->iso_frame_desc[i].actual_length = 0;
            u->iso_frame_desc[i].status = 0;
            offset += static_cast<size_t>(bytes);
        }
        u->buffer_length = static_cast<int>(offset);
        if (!slot.feedback) {
            slot.end_frame = tone_.frame_position();
        }
    }

    void submit(Slot& slot) {
        prepare(slot);
        if (::ioctl(fd_, USBDEVFS_SUBMITURB, slot.urb.get()) < 0)
            throw std::runtime_error(os_error("USBDEVFS_SUBMITURB " +
                std::string(slot.feedback ? "feedback IN" : "audio OUT") +
                " endpoint=" + std::to_string(slot.urb->endpoint)));
        slot.submitted = true;
        if (!slot.feedback)
            frames_submitted_.fetch_add(slot.urb->buffer_length / description_.format.frame_bytes(), std::memory_order_relaxed);
    }

    Slot* find_slot(void* pointer) {
        for (auto& slot : slots_)
            if (slot->urb.get() == pointer) return slot.get();
        return nullptr;
    }

    void set_error(const std::string& message) {
        std::lock_guard<std::mutex> guard(message_mutex_);
        if (error_.empty()) error_ = message;
    }

    void warning(const std::string& message) {
        std::lock_guard<std::mutex> guard(message_mutex_);
        if (!cleanup_warning_.empty()) cleanup_warning_ += " ";
        cleanup_warning_ += message;
    }

    void run() noexcept {
        bool failed = false;
        bool stop_applied = false;
        auto last_feedback = started_;
        auto last_output = started_;
        uint64_t completed_through = 0;
        try {
            // Permission failure here is harmless: scheduling preference is not
            // required and USB buffering is intentionally generous.
            ::setpriority(PRIO_PROCESS, 0, -4);
            // Feedback requests go first. Both endpoints retain several URBs
            // in flight, avoiding one-USB-frame-per-managed-call scheduling.
            for (auto& slot : slots_) submit(*slot);
            while (true) {
                const auto now = Clock::now();
                const auto elapsed = std::chrono::duration_cast<std::chrono::milliseconds>(now - started_).count();
                elapsed_ms_.store(elapsed, std::memory_order_relaxed);
                if (stop_requested_.load(std::memory_order_acquire) && !stop_applied) {
                    tone_.request_stop();
                    stop_applied = true;
                    state_.store(State::Stopping, std::memory_order_release);
                }
                if (completed_through >= tone_.finish_frame()) break;
                if (elapsed > duration_ms_ + 1500)
                    throw std::runtime_error("USB playback exceeded its wall-clock watchdog; output may have stalled.");
                if (now - last_output > std::chrono::seconds(2))
                    throw std::runtime_error("No completed USB audio OUT packets for two seconds.");
                if (now - last_feedback > std::chrono::seconds(2))
                    throw std::runtime_error("No valid 3-byte UAC1 explicit feedback for two seconds. Nominal-rate fallback has been stopped.");

                bool reaped_any = false;
                for (;;) {
                    void* completed = nullptr;
                    const int result = ::ioctl(fd_, USBDEVFS_REAPURBNDELAY, &completed);
                    if (result < 0) {
                        if (errno == EAGAIN) break;
                        if (errno == EINTR) continue;
                        throw std::runtime_error(os_error("USBDEVFS_REAPURBNDELAY"));
                    }
                    reaped_any = true;
                    Slot* slot = find_slot(completed);
                    if (!slot || !slot->submitted)
                        throw std::runtime_error("Unexpected USB completion pointer; the fd must be exclusively owned by this backend.");
                    slot->submitted = false;
                    const auto* u = slot->urb.get();
                    if (u->status < 0)
                        throw std::runtime_error(os_error(slot->feedback ? "Feedback URB completion" : "Audio URB completion", -u->status));
                    size_t offset = 0;
                    for (int i = 0; i < kPacketFrames; ++i) {
                        const auto& packet = u->iso_frame_desc[i];
                        if (packet.status != 0) {
                            packet_errors_.fetch_add(1, std::memory_order_relaxed);
                            if (!slot->feedback)
                                throw std::runtime_error(os_error("Audio isochronous packet completion", -static_cast<int>(packet.status)));
                        } else if (slot->feedback) {
                            if (packet.actual_length == 0) {
                                zero_packets_.fetch_add(1, std::memory_order_relaxed);
                            } else if (packet.actual_length <= packet.length &&
                                       packet_clock_.accept_feedback(slot->buffer.data() + offset, packet.actual_length)) {
                                last_feedback = Clock::now();
                            } else if (packet.actual_length > packet.length) {
                                throw std::runtime_error("Feedback completion exceeded its submitted buffer length.");
                            }
                        } else {
                            if (packet.actual_length != packet.length)
                                throw std::runtime_error("Short audio OUT packet: completed " +
                                    std::to_string(packet.actual_length) + " of " +
                                    std::to_string(packet.length) + " requested bytes.");
                            packets_completed_.fetch_add(1, std::memory_order_relaxed);
                            frames_completed_.fetch_add(packet.actual_length / description_.format.frame_bytes(), std::memory_order_relaxed);
                        }
                        offset += packet.length;
                    }
                    feedback_updates_.store(packet_clock_.accepted(), std::memory_order_relaxed);
                    feedback_rejected_.store(packet_clock_.rejected(), std::memory_order_relaxed);
                    feedback_samples_.store(packet_clock_.samples_per_frame(), std::memory_order_relaxed);
                    if (!slot->feedback) {
                        last_output = Clock::now();
                        completed_through = std::max(completed_through, slot->end_frame);
                    }
                    if (completed_through >= tone_.finish_frame()) break;
                    submit(*slot);
                    // Bound one completion batch so stop/watchdogs are checked
                    // even if the driver always has completions waiting.
                    if (++completion_batch_ >= 32) { completion_batch_ = 0; break; }
                }
                if (completed_through >= tone_.finish_frame()) break;
                if (!reaped_any) {
                    pollfd descriptor{};
                    descriptor.fd = fd_;
                    descriptor.events = POLLOUT | POLLERR | POLLHUP;
                    const int result = ::poll(&descriptor, 1, 20);
                    if (result < 0 && errno != EINTR)
                        throw std::runtime_error(os_error("poll USB completion"));
                    // A disconnect is handled by REAPURBNDELAY on the next
                    // pass, so already completed URBs can first be recovered.
                }
            }
            if (packet_clock_.accepted() == 0)
                throw std::runtime_error("The run ended without any valid UAC1 explicit feedback; a functioning asynchronous audio clock has not been established.");
        } catch (const std::exception& e) {
            set_error(e.what());
            failed = true;
        } catch (...) {
            set_error("Unexpected native exception in USB worker.");
            failed = true;
        }
        state_.store(State::Stopping, std::memory_order_release);
        cleanup();
        elapsed_ms_.store(std::chrono::duration_cast<std::chrono::milliseconds>(Clock::now() - started_).count());
        state_.store(failed ? State::Error : State::Completed, std::memory_order_release);
    }

    size_t pending() const {
        size_t result = 0;
        for (const auto& slot : slots_) if (slot->submitted) ++result;
        return result;
    }

    void reap_cleanup(int milliseconds) noexcept {
        const auto deadline = Clock::now() + std::chrono::milliseconds(milliseconds);
        while (pending() != 0) {
            void* completed = nullptr;
            if (::ioctl(fd_, USBDEVFS_REAPURBNDELAY, &completed) == 0) {
                if (auto* slot = find_slot(completed)) slot->submitted = false;
                continue;
            }
            const int error = errno;
            if (error == ENODEV) break; // Kernel returns queued completions first.
            if (error != EAGAIN && error != EINTR) break;
            if (Clock::now() >= deadline) break;
            pollfd descriptor{fd_, POLLOUT | POLLERR | POLLHUP, 0};
            ::poll(&descriptor, 1, 10);
        }
    }

    void release_claims() noexcept {
        for (auto it = claims_.rbegin(); it != claims_.rend(); ++it) {
            if (!it->owned) continue;
            if (::ioctl(fd_, USBDEVFS_RELEASEINTERFACE, &it->interface) < 0) {
                if (errno != ENODEV && errno != ENOENT && errno != EINVAL) {
                    try { warning(os_error("Release USB interface " + std::to_string(it->interface))); } catch (...) {}
                }
            }
            it->owned = false;
        }
    }

    void cleanup() noexcept {
        if (fd_ < 0) return;
        // USBFS DISCARDURB uses usb_kill_urb in Linux: completion is queued
        // before it returns. Reaping is still mandatory because USBFS writes
        // statuses and feedback payload into our user memory during REAP.
        for (const auto& slot : slots_) {
            if (!slot->submitted) continue;
            if (::ioctl(fd_, USBDEVFS_DISCARDURB, slot->urb.get()) < 0 &&
                errno != EINVAL && errno != ENODEV && errno != ENOENT) {
                try { warning(os_error("Cancel USB URB")); } catch (...) {}
            }
        }
        reap_cleanup(500);
        if (pending() != 0) {
            // Releasing an interface also synchronously cancels its URBs.
            release_claims();
            reap_cleanup(500);
        }
        if (alternate_active_) {
            const auto still_owned = std::find_if(claims_.begin(), claims_.end(), [this](const Claim& c) {
                return c.owned && c.interface == static_cast<unsigned int>(description_.format.stream_interface);
            });
            if (still_owned != claims_.end()) {
                try { set_alternate(0); }
                catch (const std::exception& e) { try { warning(e.what()); } catch (...) {} }
            }
            alternate_active_ = false;
        }
        release_claims();
        reap_cleanup(100);
        // Reattach only after both AS and AC are released: snd-usb-audio's
        // AudioControl probe may claim its sibling AudioStreaming interface.
        for (auto& c : claims_) {
            if (!c.detached_driver) continue;
            usbdevfs_ioctl request{};
            request.ifno = static_cast<int>(c.interface);
            request.ioctl_code = USBDEVFS_CONNECT;
            if (::ioctl(fd_, USBDEVFS_IOCTL, &request) < 0 && errno != ENODEV && errno != EBUSY) {
                try { warning(os_error("Reconnect snd-usb-audio interface " + std::to_string(c.interface)) + ". Unplug/replug the DAC if normal Android audio does not return."); } catch (...) {}
            }
            c.detached_driver = false;
        }
        if (pending() != 0) {
            try { warning("Some cancelled URBs were not reaped. The final native fd close cancels/discards remaining requests; their buffers remain retained until du_stop."); } catch (...) {}
        }
        ::close(fd_);
        fd_ = -1;
    }

    int fd_ = -1;
    Description description_;
    PacketClock packet_clock_;
    Tone tone_;
    int duration_ms_;
    bool alternate_active_ = false;
    std::vector<Claim> claims_;
    std::vector<std::unique_ptr<Slot>> slots_;
    std::thread worker_;
    std::atomic<bool> stop_requested_{false};
    std::atomic<State> state_{State::Running};
    Clock::time_point started_ = Clock::now();
    mutable std::mutex message_mutex_;
    std::string error_;
    std::string cleanup_warning_;
    std::string setup_notes_;
    std::atomic<int64_t> elapsed_ms_{0};
    std::atomic<uint64_t> frames_submitted_{0}, frames_completed_{0}, packets_completed_{0};
    std::atomic<uint64_t> packet_errors_{0}, feedback_updates_{0}, feedback_rejected_{0}, zero_packets_{0};
    std::atomic<double> feedback_samples_{48.0};
    unsigned int completion_batch_ = 0;
};

} // namespace
} // namespace dualusb

extern "C" {

int du_probe(int fd, char* json, int capacity) {
    dualusb::Description raw;
    try {
        const auto description = dualusb::inspect(fd, dualusb::kSampleRate, &raw);
        std::ostringstream s;
        s << "{\"ok\":true,\"error\":\"\"," << dualusb::format_fields(description)
          << ",\"descriptor_hex\":" << dualusb::json_escape(dualusb::descriptor_hex(description.configuration))
          << ",\"device_descriptor_hex\":" << dualusb::json_escape(dualusb::descriptor_hex(description.device))
          << ",\"notes\":\"Descriptor inspection only. No interfaces claimed and no audio emitted. Hardware volume/mute are inherited and will not be modified.\"}";
        return dualusb::copy_text(s.str(), json, capacity);
    } catch (const std::exception& e) {
        const int written = dualusb::copy_text("{\"ok\":false,\"error\":" + dualusb::json_escape(e.what()) +
            ",\"descriptor_hex\":" + dualusb::json_escape(dualusb::descriptor_hex(raw.configuration)) +
            ",\"device_descriptor_hex\":" + dualusb::json_escape(dualusb::descriptor_hex(raw.device)) + "}", json, capacity);
        return written == 0 ? -1 : written;
    } catch (...) {
        dualusb::copy_text("{\"ok\":false,\"error\":\"Unexpected native exception.\"}", json, capacity);
        return -1;
    }
}

int du_start(int fd, int rate, int frequency, double dbfs, int channel_mask,
             int duration_ms, void** handle, char* error, int capacity) {
    if (handle) *handle = nullptr;
    try {
        if (!handle) throw std::runtime_error("A native handle output is required.");
        const auto description = dualusb::inspect(fd, rate);
        auto session = std::make_unique<dualusb::Session>(fd, description, frequency, dbfs, channel_mask, duration_ms);
        session->configure(); // No URBs have been submitted if this throws.
        session->launch();    // After this succeeds, the handle remains valid even on worker error.
        *handle = session.release();
        dualusb::copy_text("", error, capacity);
        return 0;
    } catch (const std::exception& e) {
        dualusb::copy_text(e.what(), error, capacity);
        return -1;
    } catch (...) {
        dualusb::copy_text("Unexpected native exception starting USB audio.", error, capacity);
        return -1;
    }
}

int du_status(void* handle, char* json, int capacity) {
    try {
        if (!handle) throw std::runtime_error("Native USB session is null.");
        return dualusb::copy_text(static_cast<dualusb::Session*>(handle)->status(), json, capacity);
    } catch (const std::exception& e) {
        const int written = dualusb::copy_text("{\"state\":\"error\",\"running\":false,\"completed\":false,\"error\":" +
                                              dualusb::json_escape(e.what()) + "}", json, capacity);
        return written == 0 ? -1 : written;
    } catch (...) {
        dualusb::copy_text("{\"state\":\"error\",\"error\":\"Unexpected native exception.\"}", json, capacity);
        return -1;
    }
}

int du_finish(void* handle, char* json, int capacity) {
    std::unique_ptr<dualusb::Session> session(static_cast<dualusb::Session*>(handle));
    try {
        if (!session) throw std::runtime_error("Native USB session is null.");
        session->finish();
        return dualusb::copy_text(session->status(), json, capacity);
    } catch (const std::exception& e) {
        const int written = dualusb::copy_text("{\"state\":\"error\",\"error\":" + dualusb::json_escape(e.what()) + "}", json, capacity);
        return written == 0 ? -1 : written;
    } catch (...) {
        dualusb::copy_text("{\"state\":\"error\",\"error\":\"Unexpected native exception during stop.\"}", json, capacity);
        return -1;
    }
}

void du_stop(void* handle) {
    delete static_cast<dualusb::Session*>(handle);
}

const char* du_version(void) {
    return "dualusb 1.0; UAC1 full-speed; usbfs; 48000 Hz; Android arm64";
}

} // extern C

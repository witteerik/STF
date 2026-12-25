// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.
#include "stfusb.h"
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
#include <condition_variable>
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

namespace stfusb {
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
    if (length > 8192) throw std::runtime_error("Configuration descriptor exceeds the backend's 8192-byte descriptor limit.");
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
    std::string physical_port;
    std::string topology_error;
    uint32_t bus_number = 0;
    std::vector<int> ports;
};

Description inspect(int fd, int rate, Description* raw = nullptr) {
    if (fd < 0) throw std::runtime_error("USB file descriptor is invalid.");
    Description description;
    usbdevfs_conninfo_ex info{};
    const int topology = ::ioctl(fd, USBDEVFS_CONNINFO_EX(sizeof(info)), &info);
    if (topology == 0 && info.num_ports > 0 && info.num_ports <= sizeof(info.ports) && info.busnum != 0) {
        description.bus_number = info.busnum;
        description.physical_port = std::to_string(info.busnum) + "-";
        for (unsigned int i = 0; i < info.num_ports; ++i) {
            if (i != 0) description.physical_port += ".";
            description.physical_port += std::to_string(info.ports[i]);
            description.ports.push_back(info.ports[i]);
        }
    } else {
        description.topology_error = topology < 0 ? os_error("USBDEVFS_CONNINFO_EX") :
            "USB port topology was empty or truncated; transient device addresses will not be substituted.";
    }
    if (raw) *raw = description;
    description.speed = ::ioctl(fd, USBDEVFS_GET_SPEED, 0);
    if (description.speed < 0) throw std::runtime_error(os_error("USBDEVFS_GET_SPEED"));
    description.device = read_descriptor(fd, 1, 0, 18);
    if (raw) *raw = description;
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
      << ",\"rate_control\":" << (f.rate_control ? "true" : "false")
      << ",\"feature_unit_id\":" << f.feature.id
      << ",\"feature_controls\":[";
    for (size_t i = 0; i < f.feature.controls.size(); ++i) {
        if (i != 0) s << ',';
        s << f.feature.controls[i];
    }
    s << "]";
    return s.str();
}

std::string topology_fields(const Description& d) {
    std::ostringstream s;
    s << "\"topology_available\":" << (!d.physical_port.empty() ? "true" : "false")
      << ",\"physical_port\":" << json_escape(d.physical_port)
      << ",\"topology_error\":" << json_escape(d.topology_error)
      << ",\"bus_number\":" << d.bus_number << ",\"port_numbers\":[";
    for (size_t i = 0; i < d.ports.size(); ++i) {
        if (i != 0) s << ',';
        s << d.ports[i];
    }
    s << ']';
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
    uint64_t source_frames = 0;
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

struct SavedControl {
    GainControl control;
    int original = 0;
    int minimum = 0;
    int maximum = 0;
    int resolution = 0;
    int readback = 0;
    bool changed = false;
};

static_assert(sizeof(StfUsbStats) == 112, "Managed/native stats ABI must match.");

class Session {
public:
    Session(int source_fd, const Description& description, int capacity_frames, double hardware_volume_db)
        : description_(description),
          packet_clock_(description.format.rate, description.format.max_packet_bytes / description.format.frame_bytes()),
          fifo_(capacity_frames),
          scratch_(static_cast<size_t>(kPacketFrames) *
                   (description.format.max_packet_bytes / description.format.frame_bytes()) * 2),
          hardware_volume_db_(hardware_volume_db),
          minimum_prime_frames_((description.format.rate + 49) / 50) {
        if (capacity_frames < minimum_prime_frames_ || capacity_frames > description.format.rate * 2)
            throw std::runtime_error("USB PCM FIFO capacity must be between 20 ms and two seconds at the selected rate.");
        (void)make_gain_plan(description.format, hardware_volume_db);
        fd_ = ::fcntl(source_fd, F_DUPFD_CLOEXEC, 0);
        if (fd_ < 0) throw std::runtime_error(os_error("Duplicate USB file descriptor"));
        try {
            claims_.reserve(2);
            slots_.reserve(kFeedbackUrbs + kOutputUrbs);
            for (int i = 0; i < kFeedbackUrbs; ++i)
                slots_.push_back(std::make_unique<Slot>(true, description_.format));
            for (int i = 0; i < kOutputUrbs; ++i)
                slots_.push_back(std::make_unique<Slot>(false, description_.format));
            feedback_samples_.store(description.format.rate / 1000.0);
        } catch (...) {
            ::close(fd_);
            fd_ = -1;
            throw;
        }
    }

    ~Session() {
        finish();
        // Keep every URB allocation until after final fd close and worker join.
    }

    void configure() {
        claim(description_.format.control_interface);
        if (description_.format.stream_interface != description_.format.control_interface)
            claim(description_.format.stream_interface);
        set_alternate(0);
        configure_gain();
        set_alternate(description_.format.alternate_setting);
        alternate_active_ = true;
        if (description_.format.rate_control) {
            const int sample_rate = description_.format.rate;
            std::array<uint8_t, 3> rate{{static_cast<uint8_t>(sample_rate),
                static_cast<uint8_t>(sample_rate >> 8), static_cast<uint8_t>(sample_rate >> 16)}};
            const int result = control(fd_, 0x22, 1, 0x0100,
                static_cast<uint16_t>(description_.format.out_endpoint), rate.data(), 3);
            if (result < 0) throw std::runtime_error(os_error("UAC1 SET_CUR sample frequency " + std::to_string(sample_rate)));
            if (result != 3) throw std::runtime_error("UAC1 SET_CUR sample frequency returned a short result.");
            rate.fill(0);
            const int read = control(fd_, 0xa2, 0x81, 0x0100,
                static_cast<uint16_t>(description_.format.out_endpoint), rate.data(), 3);
            if (read == 3) {
                const int actual = rate[0] | (rate[1] << 8) | (rate[2] << 16);
                if (actual != sample_rate)
                    throw std::runtime_error("DAC sample-frequency readback was " + std::to_string(actual) +
                                             " Hz; expected " + std::to_string(sample_rate) + " Hz.");
                setup_notes_ = "Sample frequency set and read back. ";
            } else {
                setup_notes_ = "SET_CUR sample frequency succeeded; GET_CUR rate readback unavailable. ";
            }
        } else {
            setup_notes_ = "The format has a fixed advertised sample rate. ";
        }
        setup_notes_ += "USB hardware gain and mute set with readback. PCM is packed without attenuation, "
                        "resampling, dithering or fades. Android media volume is not used. "
                        "Separate DAC clocks are independent; the managed group must enforce its drift bound.";
    }

    void launch() {
        started_ = last_feedback_ = last_output_ = Clock::now();
        worker_ = std::thread([this] { run(); });
    }

    int write(const float* stereo, int frames) noexcept {
        try {
            std::lock_guard<std::mutex> guard(queue_mutex_);
            if (abort_requested_.load() || state_.load() == STFUSB_ERROR || state_.load() == STFUSB_STOPPED)
                return -1;
            if (state_.load() == STFUSB_DRAINING || flush_requested_)
                throw std::runtime_error("USB PCM cannot be written while draining or flushing.");
            if (!fifo_.push(stereo, frames)) return 0;
            accepted_frames_ += static_cast<uint64_t>(frames);
            return frames;
        } catch (const std::exception& e) {
            fault(e.what());
            return -1;
        } catch (...) {
            fault("Unexpected native exception in PCM write.");
            return -1;
        }
    }

    int play() noexcept {
        try {
            std::unique_lock<std::mutex> lock(queue_mutex_);
            if (abort_requested_.load()) return -1;
            if (state_.load() == STFUSB_PLAYING) return 0;
            if (state_.load() != STFUSB_PAUSED || flush_requested_)
                throw std::runtime_error("USB playback can only start from a paused, unflushed state.");
            if (fifo_.size() < minimum_prime_frames_)
                throw std::runtime_error("Prime every DAC with at least " + std::to_string(minimum_prime_frames_) +
                                         " stereo frames before Play.");
            // Confirm the DAC clock before releasing application PCM. During
            // this wait the native worker sends digital silence only.
            const auto deadline = Clock::now() + std::chrono::milliseconds(1500);
            while (feedback_updates_.load() == 0 && !abort_requested_.load()) {
                if (Clock::now() >= deadline)
                    throw std::runtime_error("No valid UAC1 explicit feedback was received before Play.");
                queue_cv_.wait_for(lock, std::chrono::milliseconds(10));
            }
            if (abort_requested_.load()) return -1;
            state_.store(STFUSB_PLAYING);
            return 0;
        } catch (const std::exception& e) {
            fault(e.what());
            return -1;
        } catch (...) {
            fault("Unexpected native exception starting PCM playback.");
            return -1;
        }
    }

    int drain(int timeout_ms) noexcept {
        try {
            if (timeout_ms < 0 || timeout_ms > 30000)
                throw std::runtime_error("Drain timeout must be between zero and 30000 ms.");
            std::unique_lock<std::mutex> lock(queue_mutex_);
            if (abort_requested_.load()) return -1;
            if (flush_requested_) throw std::runtime_error("Cannot drain while a flush is pending.");
            if (state_.load() == STFUSB_PAUSED) {
                if (fifo_.size() != 0) throw std::runtime_error("Call Play before draining a primed FIFO.");
                return 0;
            }
            if (state_.load() != STFUSB_PLAYING && state_.load() != STFUSB_DRAINING)
                return -1;
            state_.store(STFUSB_DRAINING);
            if (timeout_ms == 0) return 1;
            const auto deadline = Clock::now() + std::chrono::milliseconds(timeout_ms);
            while (state_.load() == STFUSB_DRAINING && !abort_requested_.load()) {
                if (queue_cv_.wait_until(lock, deadline) == std::cv_status::timeout) break;
            }
            if (abort_requested_.load()) return -1;
            return state_.load() == STFUSB_PAUSED ? 0 : 1;
        } catch (const std::exception& e) {
            fault(e.what());
            return -1;
        } catch (...) {
            fault("Unexpected native exception draining PCM.");
            return -1;
        }
    }

    int pause_flush(int timeout_ms) noexcept {
        try {
            if (timeout_ms < 1 || timeout_ms > 5000)
                throw std::runtime_error("Pause/flush timeout must be between 1 and 5000 ms.");
            std::unique_lock<std::mutex> lock(queue_mutex_);
            if (abort_requested_.load()) return -1;
            state_.store(STFUSB_PAUSED);
            flush_requested_ = true;
            const uint64_t requested = ++flush_sequence_;
            const auto deadline = Clock::now() + std::chrono::milliseconds(timeout_ms);
            while (flush_completed_ < requested && !abort_requested_.load()) {
                if (queue_cv_.wait_until(lock, deadline) == std::cv_status::timeout) break;
            }
            if (abort_requested_.load()) return -1;
            if (flush_completed_ < requested)
                throw std::runtime_error("USB pause/flush timed out; the group must be closed before retrying.");
            return 0;
        } catch (const std::exception& e) {
            fault(e.what());
            return -1;
        } catch (...) {
            fault("Unexpected native exception flushing PCM.");
            return -1;
        }
    }

    void abort() noexcept {
        abort_requested_.store(true, std::memory_order_release);
        queue_cv_.notify_all();
    }

    void finish() {
        abort();
        if (worker_.joinable()) worker_.join();
        // configure() can fail before the worker exists. Perform that cleanup
        // here too so open's error path can report restoration failures before
        // destroying the session.
        if (fd_ >= 0) cleanup();
    }

    std::string setup_cleanup_warning() const {
        std::lock_guard<std::mutex> guard(message_mutex_);
        std::string result = cleanup_warning_;
        if (!gain_restored_.load() && !saved_controls_.empty()) {
            if (!result.empty()) result += " ";
            result += "Restoration of the inherited USB hardware gain/mute was not confirmed; reconnect the DAC before ordinary audio use.";
        }
        return result;
    }

    StfUsbStats stats() const {
        StfUsbStats s{};
        s.abi_version = STFUSB_ABI_VERSION;
        s.struct_bytes = sizeof(s);
        s.state = state_.load();
        s.rate = description_.format.rate;
        s.minimum_prime_frames = minimum_prime_frames_;
        {
            std::lock_guard<std::mutex> guard(queue_mutex_);
            s.state = state_.load();
            s.capacity_frames = fifo_.capacity();
            s.queued_frames = fifo_.size();
            s.accepted_frames = accepted_frames_;
            s.submitted_frames = submitted_frames_;
            s.completed_frames = completed_frames_;
            s.generation = generation_;
        }
        s.underruns = underruns_.load();
        s.packet_errors = packet_errors_.load();
        s.feedback_updates = feedback_updates_.load();
        s.feedback_rejected = feedback_rejected_.load();
        s.feedback_hz = feedback_samples_.load() * 1000.0;
        s.sampled_at_ns = static_cast<uint64_t>(std::chrono::duration_cast<std::chrono::nanoseconds>(
            Clock::now().time_since_epoch()).count());
        return s;
    }

    std::string status() const {
        const auto s = stats();
        const char* label = s.state == STFUSB_PAUSED ? "paused" : s.state == STFUSB_PLAYING ? "playing" :
                            s.state == STFUSB_DRAINING ? "draining" : s.state == STFUSB_ERROR ? "error" : "stopped";
        std::string error, warning;
        {
            std::lock_guard<std::mutex> guard(message_mutex_);
            error = error_;
            warning = cleanup_warning_;
        }
        std::ostringstream json;
        json << std::setprecision(12)
          << "{\"abi_version\":" << STFUSB_ABI_VERSION
          << ",\"state\":" << json_escape(label) << ",\"state_code\":" << s.state
          << ",\"error\":" << json_escape(error)
          << ",\"capacity_frames\":" << s.capacity_frames << ",\"queued_frames\":" << s.queued_frames
          << ",\"minimum_prime_frames\":" << s.minimum_prime_frames
          << ",\"accepted_frames\":" << s.accepted_frames << ",\"submitted_frames\":" << s.submitted_frames
          << ",\"completed_frames\":" << s.completed_frames
          << ",\"underruns\":" << s.underruns << ",\"packet_errors\":" << s.packet_errors
          << ",\"feedback_updates\":" << s.feedback_updates << ",\"feedback_rejected\":" << s.feedback_rejected
          << ",\"feedback_hz\":" << s.feedback_hz << ",\"zero_feedback_packets\":" << zero_feedback_packets_.load()
          << ",\"generation\":" << s.generation << ",\"sampled_at_ns\":" << s.sampled_at_ns
          << ",\"hardware_volume_db\":" << hardware_volume_db_
          << ",\"hardware_gain_verified\":" << (gain_verified_ ? "true" : "false")
          << ",\"hardware_gain_restored\":" << (gain_restored_.load() ? "true" : "false")
          << ",\"hardware_monitor_checks\":" << gain_monitor_checks_.load()
          << ",\"hardware_last_verified_ns\":" << gain_last_verified_ns_.load()
          << ",\"hardware_controls\":[";
        for (size_t i = 0; i < saved_controls_.size(); ++i) {
            if (i != 0) json << ',';
            const auto& c = saved_controls_[i];
            json << "{\"unit\":" << c.control.unit << ",\"channel\":" << c.control.channel
                 << ",\"selector\":" << c.control.selector << ",\"original\":" << c.original
                 << ",\"target\":" << c.control.target << ",\"readback\":" << c.readback
                 << ",\"minimum\":" << c.minimum << ",\"maximum\":" << c.maximum
                 << ",\"resolution\":" << c.resolution << '}';
        }
        json << "],\"cleanup_warning\":" << json_escape(warning)
             << ",\"notes\":" << json_escape(setup_notes_)
             << ',' << format_fields(description_) << ',' << topology_fields(description_) << '}';
        return json.str();
    }

private:
    void fault(const std::string& message) noexcept {
        try {
            std::lock_guard<std::mutex> guard(message_mutex_);
            if (error_.empty()) error_ = message;
        } catch (...) {}
        faulted_.store(true);
        state_.store(STFUSB_ERROR);
        abort();
    }

    void warning(const std::string& message) {
        std::lock_guard<std::mutex> guard(message_mutex_);
        if (!cleanup_warning_.empty()) cleanup_warning_ += " ";
        cleanup_warning_ += message;
    }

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

    int read_control(const GainControl& gain, int request, int timeout_ms = 1000) {
        std::array<uint8_t, 2> data{};
        const int length = gain.selector == 1 ? 1 : 2;
        const uint16_t value = static_cast<uint16_t>((gain.selector << 8) | gain.channel);
        const uint16_t index = static_cast<uint16_t>((gain.unit << 8) | description_.format.control_interface);
        const int result = control(fd_, 0xa1, static_cast<uint8_t>(request), value, index, data.data(), length, timeout_ms);
        const std::string label = "UAC1 Feature Unit GET (unit=" + std::to_string(gain.unit) +
            ", channel=" + std::to_string(gain.channel) + ", selector=" + std::to_string(gain.selector) +
            ", request=" + std::to_string(request) + ")";
        if (result < 0) throw std::runtime_error(os_error(label));
        if (result != length) throw std::runtime_error(label + " returned a short control value.");
        if (length == 1) {
            if (data[0] > 1) throw std::runtime_error(label + " returned an invalid mute state.");
            return data[0];
        }
        const int raw = data[0] | (static_cast<int>(data[1]) << 8);
        return (raw & 0x8000) != 0 ? raw - 65536 : raw;
    }

    void write_control(const GainControl& gain, int target) {
        const uint16_t raw = static_cast<uint16_t>(target);
        std::array<uint8_t, 2> data{{static_cast<uint8_t>(raw), static_cast<uint8_t>(raw >> 8)}};
        const int length = gain.selector == 1 ? 1 : 2;
        const uint16_t value = static_cast<uint16_t>((gain.selector << 8) | gain.channel);
        const uint16_t index = static_cast<uint16_t>((gain.unit << 8) | description_.format.control_interface);
        const int result = control(fd_, 0x21, 1, value, index, data.data(), length);
        const std::string label = "UAC1 Feature Unit SET_CUR (unit=" + std::to_string(gain.unit) +
            ", channel=" + std::to_string(gain.channel) + ", selector=" + std::to_string(gain.selector) + ")";
        if (result < 0) throw std::runtime_error(os_error(label));
        if (result != length) throw std::runtime_error(label + " returned a short control result.");
    }

    void configure_gain() {
        const auto plan = make_gain_plan(description_.format, hardware_volume_db_);
        saved_controls_.reserve(plan.size());
        // Read every original control and volume bound before changing anything.
        for (const auto& gain : plan) {
            SavedControl saved;
            saved.control = gain;
            saved.original = read_control(gain, 0x81);
            if (gain.selector == 2) {
                saved.minimum = read_control(gain, 0x82);
                saved.maximum = read_control(gain, 0x83);
                saved.resolution = read_control(gain, 0x84);
                if (saved.minimum > saved.maximum || saved.resolution <= 0)
                    throw std::runtime_error("Invalid UAC1 hardware-volume bounds or resolution.");
                if (gain.target < saved.minimum || gain.target > saved.maximum)
                    throw std::runtime_error("Requested USB hardware volume is outside the DAC's reported range for channel " +
                        std::to_string(gain.channel) + ". Requested " + std::to_string(gain.target / 256.0) +
                        " dB; device range " + std::to_string(saved.minimum / 256.0) + " to " +
                        std::to_string(saved.maximum / 256.0) + " dB.");
            }
            saved_controls_.push_back(saved);
        }
        for (auto& saved : saved_controls_) {
            saved.changed = true; // Restore even if a failed SET had partial effects.
            write_control(saved.control, saved.control.target);
            saved.readback = read_control(saved.control, 0x81);
            if (saved.readback != saved.control.target)
                throw std::runtime_error("USB hardware gain/mute readback did not match the requested value; "
                    "the device may round to its reported volume resolution. Playback has not started.");
        }
        gain_verified_ = true;
        gain_last_verified_ns_.store(static_cast<uint64_t>(std::chrono::duration_cast<std::chrono::nanoseconds>(
            Clock::now().time_since_epoch()).count()));
    }

    void monitor_gain() noexcept {
        try {
            while (!abort_requested_.load()) {
                std::unique_lock<std::mutex> lock(queue_mutex_);
                queue_cv_.wait_for(lock, std::chrono::seconds(1), [this] { return abort_requested_.load(); });
                lock.unlock();
                if (abort_requested_.load()) break;
                // Control transfers run on their own thread so even a timed-out
                // GET_CUR cannot block the isochronous completion/requeue loop.
                // The worker joins this thread before restoring controls or
                // closing fd_, so its descriptor remains valid throughout.
                for (const auto& saved : saved_controls_) {
                    if (abort_requested_.load()) return;
                    const int observed = read_control(saved.control, 0x81, 100);
                    if (observed != saved.control.target)
                        throw std::runtime_error("USB hardware gain or mute changed after setup (unit=" +
                            std::to_string(saved.control.unit) + ", channel=" + std::to_string(saved.control.channel) +
                            ", selector=" + std::to_string(saved.control.selector) + "). Playback stopped; "
                            "the backend does not rewrite a changed gain during a stimulus.");
                }
                gain_monitor_checks_.fetch_add(1);
                gain_last_verified_ns_.store(static_cast<uint64_t>(std::chrono::duration_cast<std::chrono::nanoseconds>(
                    Clock::now().time_since_epoch()).count()));
            }
        } catch (const std::exception& e) {
            if (!abort_requested_.load()) fault(std::string("Hardware gain monitor: ") + e.what());
        } catch (...) {
            if (!abort_requested_.load()) fault("Unexpected native exception verifying USB hardware gain.");
        }
    }

    void restore_gain() noexcept {
        bool restored = true;
        const bool control_owned = std::any_of(claims_.begin(), claims_.end(), [this](const Claim& c) {
            return c.owned && c.interface == static_cast<unsigned int>(description_.format.control_interface);
        });
        for (auto it = saved_controls_.rbegin(); it != saved_controls_.rend(); ++it) {
            if (!it->changed) continue;
            if (!control_owned) {
                restored = false;
                try { warning("Saved USB hardware gain/mute could not be restored after interface ownership was lost."); } catch (...) {}
                break;
            }
            try {
                write_control(it->control, it->original);
                if (read_control(it->control, 0x81) != it->original)
                    throw std::runtime_error("Restored USB hardware control did not match its saved value.");
                it->changed = false;
            } catch (const std::exception& e) {
                restored = false;
                try { warning(std::string("Restore hardware gain/mute: ") + e.what()); } catch (...) {}
            } catch (...) { restored = false; }
        }
        gain_restored_.store(restored);
    }

    void prepare(Slot& slot) {
        auto* u = slot.urb.get();
        u->status = 0;
        u->actual_length = 0;
        u->error_count = 0;
        u->start_frame = 0;
        slot.source_frames = 0;
        int frames = 0;
        size_t bytes = 0;
        for (int i = 0; i < kPacketFrames; ++i) {
            const int packet_frames = slot.feedback ? 0 : packet_clock_.next_frames();
            const int packet_bytes = slot.feedback ? description_.format.feedback_packet_bytes :
                packet_frames * description_.format.frame_bytes();
            u->iso_frame_desc[i].length = static_cast<unsigned int>(packet_bytes);
            u->iso_frame_desc[i].actual_length = 0;
            u->iso_frame_desc[i].status = 0;
            frames += packet_frames;
            bytes += static_cast<size_t>(packet_bytes);
        }
        u->buffer_length = static_cast<int>(bytes);
        if (slot.feedback) {
            std::memset(slot.buffer.data(), 0, bytes);
            return;
        }
        std::fill_n(scratch_.data(), frames * 2, 0.0f);
        {
            std::lock_guard<std::mutex> guard(queue_mutex_);
            const int mode = state_.load();
            if (mode == STFUSB_PLAYING && !flush_requested_ && !abort_requested_.load()) {
                if (fifo_.size() < frames) {
                    underruns_.fetch_add(1);
                    throw std::runtime_error("USB PCM FIFO underrun: " + std::to_string(fifo_.size()) +
                        " queued frames, " + std::to_string(frames) +
                        " required. Playback stopped without inserting silence or dropping/repeating application samples. "
                        "Check producer scheduling, configured buffers and independent-DAC clock drift.");
                }
                fifo_.pop(scratch_.data(), frames);
                slot.source_frames = static_cast<uint64_t>(frames);
            } else if (mode == STFUSB_DRAINING && !flush_requested_ && !abort_requested_.load()) {
                const int available = std::min(frames, fifo_.size());
                fifo_.pop(scratch_.data(), available);
                slot.source_frames = static_cast<uint64_t>(available);
            }
        }
        pack_pcm(scratch_.data(), slot.buffer.data(), frames, description_.format);
    }

    void submit(Slot& slot) {
        prepare(slot);
        if (::ioctl(fd_, USBDEVFS_SUBMITURB, slot.urb.get()) < 0)
            throw std::runtime_error(os_error("USBDEVFS_SUBMITURB " +
                std::string(slot.feedback ? "feedback IN" : "audio OUT") +
                " endpoint=" + std::to_string(slot.urb->endpoint)));
        slot.submitted = true;
        if (!slot.feedback && slot.source_frames != 0) {
            std::lock_guard<std::mutex> guard(queue_mutex_);
            submitted_frames_ += slot.source_frames;
        }
    }

    Slot* find_slot(void* pointer) {
        for (auto& slot : slots_)
            if (slot->urb.get() == pointer) return slot.get();
        return nullptr;
    }

    Slot* reap_one() {
        for (;;) {
            void* completed = nullptr;
            if (::ioctl(fd_, USBDEVFS_REAPURBNDELAY, &completed) < 0) {
                if (errno == EAGAIN) return nullptr;
                if (errno == EINTR) continue;
                throw std::runtime_error(os_error("USBDEVFS_REAPURBNDELAY"));
            }
            Slot* slot = find_slot(completed);
            if (!slot || !slot->submitted)
                throw std::runtime_error("Unexpected USB completion pointer; the fd must be exclusively owned by this backend.");
            slot->submitted = false;
            return slot;
        }
    }

    void completed(Slot& slot) {
        const auto* u = slot.urb.get();
        if (u->status < 0)
            throw std::runtime_error(os_error(slot.feedback ? "Feedback URB completion" : "Audio URB completion", -u->status));
        size_t offset = 0;
        for (int i = 0; i < kPacketFrames; ++i) {
            const auto& packet = u->iso_frame_desc[i];
            if (packet.status != 0) {
                packet_errors_.fetch_add(1);
                if (!slot.feedback)
                    throw std::runtime_error(os_error("Audio isochronous packet completion", -static_cast<int>(packet.status)));
            } else if (slot.feedback) {
                if (packet.actual_length > packet.length)
                    throw std::runtime_error("Feedback completion exceeded its submitted buffer length.");
                if (packet.actual_length == 0) {
                    zero_feedback_packets_.fetch_add(1);
                } else if (packet_clock_.accept_feedback(slot.buffer.data() + offset, packet.actual_length)) {
                    last_feedback_ = Clock::now();
                }
            } else if (packet.actual_length != packet.length) {
                throw std::runtime_error("Short audio OUT packet: completed " + std::to_string(packet.actual_length) +
                                         " of " + std::to_string(packet.length) + " requested bytes.");
            }
            offset += packet.length;
        }
        if (slot.feedback) {
            feedback_updates_.store(packet_clock_.accepted());
            feedback_rejected_.store(packet_clock_.rejected());
            feedback_samples_.store(packet_clock_.samples_per_frame());
            queue_cv_.notify_all();
        } else {
            last_output_ = Clock::now();
            std::lock_guard<std::mutex> guard(queue_mutex_);
            completed_frames_ += slot.source_frames;
        }
    }

    size_t pending(bool outputs_only = false) const {
        size_t result = 0;
        for (const auto& slot : slots_)
            if (slot->submitted && (!outputs_only || !slot->feedback)) ++result;
        return result;
    }

    void apply_flush() {
        uint64_t requested;
        {
            std::lock_guard<std::mutex> guard(queue_mutex_);
            if (!flush_requested_) return;
            requested = flush_sequence_;
        }
        for (const auto& slot : slots_) {
            if (slot->feedback || !slot->submitted) continue;
            if (::ioctl(fd_, USBDEVFS_DISCARDURB, slot->urb.get()) < 0 &&
                errno != EINVAL && errno != ENODEV && errno != ENOENT)
                throw std::runtime_error(os_error("Cancel audio OUT URB during flush"));
        }
        const auto deadline = Clock::now() + std::chrono::milliseconds(1000);
        while (pending(true) != 0 && !abort_requested_.load()) {
            if (Slot* slot = reap_one()) {
                if (slot->feedback) { completed(*slot); submit(*slot); }
            } else {
                if (Clock::now() >= deadline) throw std::runtime_error("Timed out reaping cancelled audio OUT URBs.");
                pollfd descriptor{fd_, POLLOUT | POLLERR | POLLHUP, 0};
                ::poll(&descriptor, 1, 5);
            }
        }
        if (abort_requested_.load()) return;
        {
            std::lock_guard<std::mutex> guard(queue_mutex_);
            fifo_.clear();
            accepted_frames_ = submitted_frames_ = completed_frames_ = 0;
            ++generation_;
            state_.store(STFUSB_PAUSED);
        }
        // Re-establish the complete silent OUT pipeline BEFORE acknowledging the
        // flush; otherwise a concurrent Play could instantly consume 64 ms of a
        // newly primed 20 ms FIFO while the empty pipeline is being filled.
        for (auto& slot : slots_)
            if (!slot->feedback) submit(*slot);
        last_output_ = Clock::now();
        {
            std::lock_guard<std::mutex> guard(queue_mutex_);
            flush_requested_ = false;
            flush_completed_ = requested;
        }
        queue_cv_.notify_all();
    }

    void update_drain() {
        std::lock_guard<std::mutex> guard(queue_mutex_);
        if (state_.load() == STFUSB_DRAINING && fifo_.size() == 0 && completed_frames_ >= accepted_frames_) {
            state_.store(STFUSB_PAUSED);
            queue_cv_.notify_all();
        }
    }

    void run() noexcept {
        try {
            ::setpriority(PRIO_PROCESS, 0, -4); // Best effort, not required.
            gain_monitor_ = std::thread([this] { monitor_gain(); });
            for (auto& slot : slots_) {
                if (abort_requested_.load()) break;
                submit(*slot);
            }
            while (!abort_requested_.load(std::memory_order_acquire)) {
                apply_flush();
                if (abort_requested_.load()) break;
                const auto now = Clock::now();
                if (now - last_output_ > std::chrono::seconds(2))
                    throw std::runtime_error("No completed USB audio OUT packets for two seconds.");
                if (now - last_feedback_ > std::chrono::seconds(2))
                    throw std::runtime_error("No valid 3-byte UAC1 feedback for two seconds; PCM playback has been stopped.");
                bool any = false;
                for (int count = 0; count < 32 && !abort_requested_.load(); ++count) {
                    Slot* slot = reap_one();
                    if (!slot) break;
                    any = true;
                    completed(*slot);
                    update_drain();
                    if (!abort_requested_.load()) submit(*slot);
                    {
                        std::lock_guard<std::mutex> guard(queue_mutex_);
                        if (flush_requested_) break;
                    }
                }
                if (!any) {
                    pollfd descriptor{fd_, POLLOUT | POLLERR | POLLHUP, 0};
                    const int result = ::poll(&descriptor, 1, 10);
                    if (result < 0 && errno != EINTR)
                        throw std::runtime_error(os_error("poll USB completion"));
                }
            }
        } catch (const std::exception& e) {
            fault(e.what());
        } catch (...) {
            fault("Unexpected native exception in the USB PCM worker.");
        }
        abort();
        if (gain_monitor_.joinable()) gain_monitor_.join();
        cleanup();
        state_.store(faulted_.load() ? STFUSB_ERROR : STFUSB_STOPPED);
        queue_cv_.notify_all();
    }

    void reap_cleanup(int milliseconds) noexcept {
        const auto deadline = Clock::now() + std::chrono::milliseconds(milliseconds);
        while (pending() != 0) {
            void* completion = nullptr;
            if (::ioctl(fd_, USBDEVFS_REAPURBNDELAY, &completion) == 0) {
                if (auto* slot = find_slot(completion)) slot->submitted = false;
                continue;
            }
            const int error = errno;
            if (error == ENODEV) break;
            if (error != EAGAIN && error != EINTR) break;
            if (Clock::now() >= deadline) break;
            pollfd descriptor{fd_, POLLOUT | POLLERR | POLLHUP, 0};
            ::poll(&descriptor, 1, 10);
        }
    }

    void release_claims() noexcept {
        for (auto it = claims_.rbegin(); it != claims_.rend(); ++it) {
            if (!it->owned) continue;
            if (::ioctl(fd_, USBDEVFS_RELEASEINTERFACE, &it->interface) < 0 &&
                errno != ENODEV && errno != ENOENT && errno != EINVAL) {
                try { warning(os_error("Release USB interface " + std::to_string(it->interface))); } catch (...) {}
            }
            it->owned = false;
        }
    }

    void cleanup() noexcept {
        if (fd_ < 0) return;
        for (const auto& slot : slots_) {
            if (!slot->submitted) continue;
            if (::ioctl(fd_, USBDEVFS_DISCARDURB, slot->urb.get()) < 0 &&
                errno != EINVAL && errno != ENODEV && errno != ENOENT) {
                try { warning(os_error("Cancel USB URB")); } catch (...) {}
            }
        }
        reap_cleanup(500);
        if (pending() != 0) {
            release_claims();
            reap_cleanup(500);
        }
        if (alternate_active_) {
            const bool stream_owned = std::any_of(claims_.begin(), claims_.end(), [this](const Claim& c) {
                return c.owned && c.interface == static_cast<unsigned int>(description_.format.stream_interface);
            });
            if (stream_owned) {
                try { set_alternate(0); }
                catch (const std::exception& e) { try { warning(e.what()); } catch (...) {} }
            }
            alternate_active_ = false;
        }
        restore_gain();
        release_claims();
        reap_cleanup(100);
        // AudioControl's kernel probe may claim its sibling AS interface, so all
        // userspace claims must be released before reconnecting either one.
        for (auto& c : claims_) {
            if (!c.detached_driver) continue;
            usbdevfs_ioctl request{};
            request.ifno = static_cast<int>(c.interface);
            request.ioctl_code = USBDEVFS_CONNECT;
            if (::ioctl(fd_, USBDEVFS_IOCTL, &request) < 0 && errno != ENODEV && errno != EBUSY) {
                try { warning(os_error("Reconnect snd-usb-audio interface " + std::to_string(c.interface)) +
                    ". Reconnect the DAC if ordinary Android audio does not return."); } catch (...) {}
            }
            c.detached_driver = false;
        }
        if (pending() != 0) {
            try { warning("Some cancelled URBs were not reaped. Final fd close cancels/discards remaining requests; "
                          "their buffers remain retained until stfusb_close."); } catch (...) {}
        }
        ::close(fd_);
        fd_ = -1;
    }

    int fd_ = -1;
    Description description_;
    PacketClock packet_clock_;
    PcmFifo fifo_;
    std::vector<float> scratch_;
    double hardware_volume_db_;
    int minimum_prime_frames_;
    bool alternate_active_ = false;
    bool gain_verified_ = false;
    std::atomic<bool> gain_restored_{false};
    std::vector<Claim> claims_;
    std::vector<SavedControl> saved_controls_;
    std::vector<std::unique_ptr<Slot>> slots_;
    std::thread worker_, gain_monitor_;
    std::atomic<bool> abort_requested_{false}, faulted_{false};
    std::atomic<int> state_{STFUSB_PAUSED};
    mutable std::mutex queue_mutex_;
    std::condition_variable queue_cv_;
    bool flush_requested_ = false;
    uint64_t flush_sequence_ = 0, flush_completed_ = 0;
    uint64_t accepted_frames_ = 0, submitted_frames_ = 0, completed_frames_ = 0, generation_ = 0;
    Clock::time_point started_ = Clock::now(), last_feedback_ = started_, last_output_ = started_;
    mutable std::mutex message_mutex_;
    std::string error_, cleanup_warning_, setup_notes_;
    std::atomic<uint64_t> underruns_{0}, packet_errors_{0}, feedback_updates_{0}, feedback_rejected_{0}, zero_feedback_packets_{0};
    std::atomic<double> feedback_samples_{0};
    std::atomic<uint64_t> gain_monitor_checks_{0}, gain_last_verified_ns_{0};
};

} // namespace
} // namespace stfusb

extern "C" {

int stfusb_probe(int fd, int rate, char* json, int capacity) {
    stfusb::Description raw;
    try {
        const auto description = stfusb::inspect(fd, rate, &raw);
        std::ostringstream s;
        s << "{\"ok\":true,\"error\":\"\",\"abi_version\":" << STFUSB_ABI_VERSION
          << ',' << stfusb::format_fields(description) << ',' << stfusb::topology_fields(description)
          << ",\"supported_rates\":[";
        bool first = true;
        for (const int candidate : {44100, 48000, 88200, 96000}) {
            try { (void)stfusb::select_format(description.device, description.configuration, description.speed, candidate); }
            catch (const std::exception&) { continue; }
            if (!first) s << ',';
            s << candidate;
            first = false;
        }
        s << "],\"descriptor_hex\":" << stfusb::json_escape(stfusb::descriptor_hex(description.configuration))
          << ",\"device_descriptor_hex\":" << stfusb::json_escape(stfusb::descriptor_hex(description.device))
          << ",\"notes\":\"Read-only descriptor inspection. Native open will require readable UAC1 volume/mute controls and establish the configured hardware gain.\"}";
        return stfusb::copy_text(s.str(), json, capacity);
    } catch (const std::exception& e) {
        const int result = stfusb::copy_text("{\"ok\":false,\"error\":" + stfusb::json_escape(e.what()) +
            ',' + stfusb::topology_fields(raw) +
            ",\"descriptor_hex\":" + stfusb::json_escape(stfusb::descriptor_hex(raw.configuration)) +
            ",\"device_descriptor_hex\":" + stfusb::json_escape(stfusb::descriptor_hex(raw.device)) + "}", json, capacity);
        return result == 0 ? -1 : result;
    } catch (...) {
        stfusb::copy_text("{\"ok\":false,\"error\":\"Unexpected native probe exception.\"}", json, capacity);
        return -1;
    }
}

int stfusb_open(int fd, int rate, int capacity_frames, double hardware_volume_db,
                void** handle, char* error, int capacity) {
    if (handle) *handle = nullptr;
    std::unique_ptr<stfusb::Session> session;
    const auto report_failure = [&](const std::string& primary) {
        std::string message = primary;
        if (session) {
            try {
                session->finish();
                const auto warning = session->setup_cleanup_warning();
                if (!warning.empty()) message += " Cleanup warning: " + warning;
            } catch (...) {
                message += " Native cleanup could not be confirmed; reconnect the DAC before ordinary audio use.";
            }
        }
        stfusb::copy_text(message, error, capacity);
        return -1;
    };
    try {
        if (!handle) throw std::runtime_error("A native handle output is required.");
        const auto description = stfusb::inspect(fd, rate);
        session = std::make_unique<stfusb::Session>(fd, description, capacity_frames, hardware_volume_db);
        session->configure(); // No URBs have been submitted if this throws.
        session->launch();    // Once thread creation succeeds, keep the handle even if the worker fails.
        *handle = session.release();
        stfusb::copy_text("", error, capacity);
        return 0;
    } catch (const std::exception& e) {
        return report_failure(e.what());
    } catch (...) {
        return report_failure("Unexpected native exception opening USB audio.");
    }
}

int stfusb_write(void* handle, const float* stereo, int frames) {
    return handle ? static_cast<stfusb::Session*>(handle)->write(stereo, frames) : -1;
}
int stfusb_play(void* handle) { return handle ? static_cast<stfusb::Session*>(handle)->play() : -1; }
int stfusb_drain(void* handle, int timeout_ms) { return handle ? static_cast<stfusb::Session*>(handle)->drain(timeout_ms) : -1; }
int stfusb_pause_flush(void* handle, int timeout_ms) { return handle ? static_cast<stfusb::Session*>(handle)->pause_flush(timeout_ms) : -1; }
void stfusb_abort(void* handle) { if (handle) static_cast<stfusb::Session*>(handle)->abort(); }

int stfusb_get_stats(void* handle, StfUsbStats* stats, int size) {
    try {
        if (!handle || !stats || size != sizeof(StfUsbStats)) return -1;
        *stats = static_cast<stfusb::Session*>(handle)->stats();
        return 0;
    } catch (...) { return -1; }
}

int stfusb_status(void* handle, char* json, int capacity) {
    try {
        if (!handle) throw std::runtime_error("Native USB session is null.");
        return stfusb::copy_text(static_cast<stfusb::Session*>(handle)->status(), json, capacity);
    } catch (const std::exception& e) {
        const int result = stfusb::copy_text("{\"state\":\"error\",\"error\":" + stfusb::json_escape(e.what()) + "}", json, capacity);
        return result == 0 ? -1 : result;
    } catch (...) {
        stfusb::copy_text("{\"state\":\"error\",\"error\":\"Unexpected native status exception.\"}", json, capacity);
        return -1;
    }
}

int stfusb_close(void* handle, char* json, int capacity) {
    std::unique_ptr<stfusb::Session> session(static_cast<stfusb::Session*>(handle));
    try {
        if (!session) throw std::runtime_error("Native USB session is null.");
        session->finish();
        return stfusb::copy_text(session->status(), json, capacity);
    } catch (const std::exception& e) {
        const int result = stfusb::copy_text("{\"state\":\"error\",\"error\":" + stfusb::json_escape(e.what()) + "}", json, capacity);
        return result == 0 ? -1 : result;
    } catch (...) {
        stfusb::copy_text("{\"state\":\"error\",\"error\":\"Unexpected native close exception.\"}", json, capacity);
        return -1;
    }
}

const char* stfusb_version(void) {
    return "stfusb ABI 1; UAC1 full-speed exact PCM; independent DAC clocks; hardware gain readback";
}

} // extern C

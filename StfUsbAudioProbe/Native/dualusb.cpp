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
#include <locale>
#include <memory>
#include <mutex>
#include <optional>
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
    s.imbue(std::locale::classic());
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
      << ",\"terminal_link\":" << f.terminal_link
      << ",\"feature_unit_id\":" << f.feature.id
      << ",\"feature_controls\":[";
    for (size_t i = 0; i < f.feature.controls.size(); ++i) {
        if (i != 0) s << ',';
        s << f.feature.controls[i];
    }
    s << "],\"feature_error\":" << json_escape(f.feature_error);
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

struct SavedControl {
    GainControl control;
    // Keep exact unsigned wire values, including the UAC1 0x8000 silence code.
    std::optional<int> original, minimum, maximum, resolution, readback;
    bool changed = false;
    std::string read_error;
};

int volume_units(int raw) {
    return (raw & 0x8000) != 0 ? raw - 65536 : raw;
}

class Session {
public:
    Session(int source_fd, const Description& description, int frequency, double dbfs,
            int channel_mask, int duration_ms, bool control_hardware_gain, double hardware_db)
        : description_(description), packet_clock_(description.format.max_packet_bytes /
                                                   description.format.frame_bytes()),
          tone_(description.format, frequency, dbfs, channel_mask, duration_ms),
          duration_ms_(duration_ms), control_hardware_gain_(control_hardware_gain),
          hardware_db_(hardware_db) {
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
        // Alternate-setting/rate changes can reset controls on a device. Take
        // the snapshot and apply any explicitly requested test gain only after
        // those changes, while both interfaces are owned and before any URBs.
        configure_hardware();
        setup_notes_ += control_hardware_gain_
            ? "Hardware gain/mute set with exact readback for this test; saved controls will be restored on orderly stop. "
            : "Hardware volume/mute are inherited and not modified. ";
        setup_notes_ += "Hardware diagnostics are setup snapshots, not live readings; successful USB packets do not establish acoustic output level.";
    }

    void launch() {
        started_ = Clock::now();
        worker_ = std::thread([this] { run(); });
    }

    void request_stop() { stop_requested_.store(true, std::memory_order_release); }

    void finish() {
        request_stop();
        if (worker_.joinable()) worker_.join();
        // Also cover configuration/thread-creation failures, when no worker
        // exists to restore temporarily changed hardware controls.
        if (fd_ >= 0) cleanup();
    }

    std::string setup_cleanup_warning() const {
        std::lock_guard<std::mutex> guard(message_mutex_);
        return cleanup_warning_;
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
        // Read completion first: its release publishes both the result and
        // attempted=true, preventing an inconsistent false/succeeded snapshot.
        const bool restore_complete = gain_restore_complete_.load(std::memory_order_acquire);
        const bool restore_attempted = gain_restore_attempted_.load(std::memory_order_relaxed);
        std::ostringstream s;
        s.imbue(std::locale::classic());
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
          << ",\"hardware\":{" << hardware_snapshot_
          << ",\"restore_attempted\":" << (restore_attempted ? "true" : "false")
          << ",\"restore_succeeded\":";
        if (restore_complete)
            s << (gain_restore_succeeded_.load(std::memory_order_relaxed) ? "true" : "false");
        else s << "null";
        s << '}'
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

    int read_gain_control(const GainControl& gain, int request) {
        std::array<uint8_t, 2> data{};
        const int length = gain.selector == 1 ? 1 : 2;
        const uint16_t value = static_cast<uint16_t>((gain.selector << 8) | gain.channel);
        const uint16_t index = static_cast<uint16_t>((gain.unit << 8) | description_.format.control_interface);
        const int result = control(fd_, 0xa1, static_cast<uint8_t>(request), value, index,
                                   data.data(), static_cast<uint16_t>(length), 250);
        const std::string label = "UAC1 Feature Unit GET (unit=" + std::to_string(gain.unit) +
            ", channel=" + std::to_string(gain.channel) + ", selector=" + std::to_string(gain.selector) +
            ", request=" + std::to_string(request) + ")";
        if (result < 0) throw std::runtime_error(os_error(label));
        if (result != length) throw std::runtime_error(label + " returned a short control value.");
        if (length == 1) {
            if (data[0] > 1) throw std::runtime_error(label + " returned an invalid mute state.");
            return data[0];
        }
        return data[0] | (static_cast<int>(data[1]) << 8);
    }

    void write_gain_control(const GainControl& gain, int raw_value) {
        const uint16_t raw = static_cast<uint16_t>(raw_value);
        std::array<uint8_t, 2> data{{static_cast<uint8_t>(raw), static_cast<uint8_t>(raw >> 8)}};
        const int length = gain.selector == 1 ? 1 : 2;
        const uint16_t value = static_cast<uint16_t>((gain.selector << 8) | gain.channel);
        const uint16_t index = static_cast<uint16_t>((gain.unit << 8) | description_.format.control_interface);
        const int result = control(fd_, 0x21, 1, value, index,
                                   data.data(), static_cast<uint16_t>(length), 250);
        const std::string label = "UAC1 Feature Unit SET_CUR (unit=" + std::to_string(gain.unit) +
            ", channel=" + std::to_string(gain.channel) + ", selector=" + std::to_string(gain.selector) + ")";
        if (result < 0) throw std::runtime_error(os_error(label));
        if (result != length) throw std::runtime_error(label + " returned a short control result.");
    }

    void gain_read_problem(SavedControl& saved, const std::string& message) {
        // Bound repeated control errors so diagnostics stay within the managed
        // status buffer even when several GET requests fail with long hints.
        auto append = [&](std::string& destination, size_t limit) {
            if (destination.size() >= limit) return;
            if (!destination.empty()) destination += " ";
            const size_t available = limit - destination.size();
            if (message.size() <= available) destination += message;
            else if (available > 3) destination += message.substr(0, available - 3) + "...";
        };
        append(saved.read_error, 512);
        append(hardware_read_error_, 1536);
    }

    std::string hardware_snapshot() const {
        std::ostringstream s;
        s.imbue(std::locale::classic());
        s << std::setprecision(12)
          << "\"mode\":" << json_escape(control_hardware_gain_ ? "controlled" : "inherited")
          << ",\"snapshot_stage\":\"setup_before_streaming\",\"requested_db\":";
        if (control_hardware_gain_) s << hardware_db_; else s << "null";
        s << ",\"feature_unit_id\":" << description_.format.feature.id
          << ",\"read_error\":" << json_escape(hardware_read_error_)
          << ",\"verified\":" << (hardware_verified_ ? "true" : "false")
          << ",\"controls\":[";
        auto raw_field = [&](const char* key, const std::optional<int>& value) {
            s << ",\"" << key << "\":";
            if (value) s << *value; else s << "null";
        };
        auto db_field = [&](const char* key, const std::optional<int>& value) {
            s << ",\"" << key << "\":";
            if (value && *value != 0x8000) s << volume_units(*value) / 256.0;
            else s << "null";
        };
        auto bool_field = [&](const char* key, const std::optional<int>& value, int true_value) {
            s << ",\"" << key << "\":";
            if (value) s << (*value == true_value ? "true" : "false"); else s << "null";
        };
        for (size_t i = 0; i < saved_controls_.size(); ++i) {
            if (i != 0) s << ',';
            const auto& saved = saved_controls_[i];
            const bool volume = saved.control.selector == 2;
            const std::optional<int> applied = saved.changed
                ? std::optional<int>(static_cast<uint16_t>(saved.control.target)) : std::nullopt;
            s << "{\"unit\":" << saved.control.unit << ",\"channel\":" << saved.control.channel
              << ",\"selector\":" << saved.control.selector
              << ",\"kind\":" << json_escape(volume ? "volume" : "mute");
            raw_field("original_raw", saved.original);
            raw_field("applied_raw", applied);
            raw_field("readback_raw", saved.readback);
            if (volume) {
                db_field("original_db", saved.original);
                bool_field("original_silent", saved.original, 0x8000);
                db_field("applied_db", applied);
                db_field("readback_db", saved.readback);
                raw_field("minimum_raw", saved.minimum);
                db_field("minimum_db", saved.minimum);
                raw_field("maximum_raw", saved.maximum);
                db_field("maximum_db", saved.maximum);
                raw_field("resolution_raw", saved.resolution);
                db_field("resolution_db", saved.resolution);
            } else {
                bool_field("original_mute", saved.original, 1);
                bool_field("applied_mute", applied, 1);
                bool_field("readback_mute", saved.readback, 1);
            }
            s << ",\"read_error\":" << json_escape(saved.read_error) << '}';
        }
        s << ']';
        return s.str();
    }

    void configure_hardware() {
        std::vector<GainControl> plan;
        try {
            plan = control_hardware_gain_ ? make_gain_plan(description_.format, hardware_db_)
                                          : enumerate_gain_controls(description_.format);
        } catch (const std::runtime_error& e) {
            if (control_hardware_gain_) throw;
            hardware_read_error_ = e.what();
            hardware_snapshot_ = hardware_snapshot();
            return;
        }
        saved_controls_.reserve(plan.size());
        for (const auto& gain : plan) {
            SavedControl saved;
            saved.control = gain;
            auto read = [&](int request, std::optional<int>& value) {
                try { value = read_gain_control(gain, request); }
                catch (const std::runtime_error& e) { gain_read_problem(saved, e.what()); }
            };
            read(0x81, saved.original);
            if (gain.selector == 2) {
                read(0x82, saved.minimum);
                read(0x83, saved.maximum);
                read(0x84, saved.resolution);
                if (saved.minimum && saved.maximum && saved.resolution &&
                    (*saved.minimum == 0x8000 || *saved.maximum == 0x8000 ||
                     volume_units(*saved.minimum) > volume_units(*saved.maximum) ||
                     volume_units(*saved.resolution) <= 0))
                    gain_read_problem(saved, "Invalid UAC1 hardware-volume bounds or resolution for channel " +
                        std::to_string(gain.channel) + ".");
            }
            saved_controls_.push_back(std::move(saved));
        }
        if (control_hardware_gain_) {
            // Snapshot every original raw control and all volume bounds before
            // the first write. A missing/invalid value aborts without mutation.
            if (!hardware_read_error_.empty())
                throw std::runtime_error("Unable to establish USB hardware gain: " + hardware_read_error_);
            for (const auto& saved : saved_controls_) {
                if (saved.control.selector != 2) continue;
                if (saved.control.target < volume_units(*saved.minimum) ||
                    saved.control.target > volume_units(*saved.maximum))
                    throw std::runtime_error("Requested USB hardware gain is outside the DAC's reported range for channel " +
                        std::to_string(saved.control.channel) + ".");
            }
            // Plan ordering is volume first, then mute. No sample is queued
            // until every write has exact GET_CUR readback. Never choose MAX.
            for (auto& saved : saved_controls_) {
                saved.changed = true; // A failed SET may still have had effects.
                write_gain_control(saved.control, saved.control.target);
                saved.readback = read_gain_control(saved.control, 0x81);
                if (*saved.readback != static_cast<uint16_t>(saved.control.target))
                    throw std::runtime_error("USB hardware gain/mute readback did not match the requested value; "
                        "the device may round to its reported resolution. Playback has not started.");
            }
            // Confirm the complete final state once more after the last mute
            // write, so a later setup control cannot silently undo an earlier
            // value that was already verified.
            for (auto& saved : saved_controls_) {
                saved.readback = read_gain_control(saved.control, 0x81);
                if (*saved.readback != static_cast<uint16_t>(saved.control.target))
                    throw std::runtime_error("USB hardware gain/mute changed during final setup readback. Playback has not started.");
            }
            hardware_verified_ = true;
        }
        // Immutable after launch: the status/ISO paths never perform control
        // I/O or read the saved_controls_ entries that cleanup will mutate.
        hardware_snapshot_ = hardware_snapshot();
    }

    void restore_hardware() noexcept {
        const bool changed = std::any_of(saved_controls_.begin(), saved_controls_.end(),
            [](const SavedControl& saved) { return saved.changed; });
        if (!changed) return;
        gain_restore_attempted_.store(true);
        bool restored = true;
        const bool control_owned = std::any_of(claims_.begin(), claims_.end(), [this](const Claim& c) {
            return c.owned && c.interface == static_cast<unsigned int>(description_.format.control_interface);
        });
        for (auto it = saved_controls_.rbegin(); it != saved_controls_.rend(); ++it) {
            if (!it->changed) continue;
            if (!control_owned) {
                restored = false;
                try { warning("Saved USB hardware gain/mute restoration is unconfirmed because AudioControl interface ownership was lost."); } catch (...) {}
                break;
            }
            try {
                write_gain_control(it->control, *it->original);
                if (read_gain_control(it->control, 0x81) != *it->original)
                    throw std::runtime_error("Restored USB hardware control did not match its saved raw value.");
                it->changed = false;
            } catch (const std::exception& e) {
                restored = false;
                try { warning(std::string("Restore hardware gain/mute: ") + e.what()); } catch (...) {}
            } catch (...) {
                restored = false;
                try { warning("Unexpected error restoring saved USB hardware gain/mute."); } catch (...) {}
            }
        }
        if (control_owned) {
            // Confirm all saved controls after the last restore write, including
            // controls left untouched by a partially failed setup. A later SET
            // must not silently undo an earlier restored value.
            for (const auto& saved : saved_controls_) {
                try {
                    if (!saved.original || read_gain_control(saved.control, 0x81) != *saved.original)
                        throw std::runtime_error("Final restore readback differs from the saved raw USB control.");
                } catch (const std::exception& e) {
                    restored = false;
                    try { warning(std::string("Restore hardware gain/mute: ") + e.what()); } catch (...) {}
                } catch (...) {
                    restored = false;
                    try { warning("Unexpected error verifying final hardware gain/mute restoration."); } catch (...) {}
                }
            }
        }
        gain_restore_succeeded_.store(restored, std::memory_order_relaxed);
        gain_restore_complete_.store(true, std::memory_order_release);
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
        // Keep the final JSON report usable even if many cancellation/control
        // requests fail together. Restoration success also has its own field.
        constexpr size_t limit = 4096;
        if (cleanup_warning_.size() >= limit) return;
        if (!cleanup_warning_.empty()) cleanup_warning_ += " ";
        cleanup_warning_ += message;
        if (cleanup_warning_.size() > limit) {
            cleanup_warning_.resize(limit - 3);
            cleanup_warning_ += "...";
        }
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
        // All output URBs have been cancelled/reaped and the streaming
        // alternate is disabled. Restore only while our AC claim is retained;
        // a preceding emergency release is reported, never implicitly undone.
        restore_hardware();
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
    bool control_hardware_gain_;
    double hardware_db_;
    bool hardware_verified_ = false;
    std::vector<SavedControl> saved_controls_;
    std::string hardware_read_error_;
    std::string hardware_snapshot_;
    std::atomic<bool> gain_restore_attempted_{false};
    std::atomic<bool> gain_restore_complete_{false};
    std::atomic<bool> gain_restore_succeeded_{false};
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
    return du_start_with_gain(fd, rate, frequency, dbfs, channel_mask, duration_ms,
                             0, 0.0, handle, error, capacity);
}

int du_start_with_gain(int fd, int rate, int frequency, double digital_dbfs,
                      int channel_mask, int duration_ms, int control_hardware_gain,
                      double hardware_db, void** handle, char* error, int capacity) {
    if (handle) *handle = nullptr;
    std::unique_ptr<dualusb::Session> session;
    auto failure = [&](std::string message) {
        if (session) {
            try {
                session->finish();
                const auto warning = session->setup_cleanup_warning();
                if (!warning.empty()) {
                    message += " Cleanup warning: " + warning.substr(0, 1536);
                    if (warning.size() > 1536) message += "...";
                }
            } catch (const std::exception& e) {
                message += std::string(" Cleanup could not be confirmed: ") + e.what();
            } catch (...) {
                message += " Cleanup could not be confirmed after failed native start.";
            }
        }
        dualusb::copy_text(message, error, capacity);
        return -1;
    };
    try {
        if (!handle) throw std::runtime_error("A native handle output is required.");
        if (control_hardware_gain != 0 && control_hardware_gain != 1)
            throw std::runtime_error("USB hardware-gain mode must be 0 (inherited) or 1 (controlled).");
        if (control_hardware_gain == 1 && (!std::isfinite(hardware_db) || hardware_db <= -128.0 || hardware_db > 0.0))
            throw std::runtime_error("Diagnostic USB hardware gain must be finite, greater than -128 dB and at most 0 dB.");
        const auto description = dualusb::inspect(fd, rate);
        session = std::make_unique<dualusb::Session>(fd, description, frequency, digital_dbfs,
            channel_mask, duration_ms, control_hardware_gain == 1, hardware_db);
        session->configure(); // No URBs have been submitted if this throws.
        session->launch();    // After this succeeds, the handle remains valid even on worker error.
        *handle = session.release();
        dualusb::copy_text("", error, capacity);
        return 0;
    } catch (const std::exception& e) {
        return failure(e.what());
    } catch (...) {
        return failure("Unexpected native exception starting USB audio.");
    }
}

int du_gain_api_version(void) {
    return 1;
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
#define DU_STRINGIFY_IMPL(value) #value
#define DU_STRINGIFY(value) DU_STRINGIFY_IMPL(value)
#if defined(__ANDROID_API__)
#define DU_PLATFORM_VERSION "Android API " DU_STRINGIFY(__ANDROID_API__)
#else
#define DU_PLATFORM_VERSION "host test"
#endif
#if defined(__aarch64__)
#define DU_ARCH "arm64-v8a"
#elif defined(__arm__)
#define DU_ARCH "armeabi-v7a"
#elif defined(__x86_64__)
#define DU_ARCH "x86_64"
#else
#define DU_ARCH "other architecture"
#endif
    return "dualusb 1.1; gain-api=1; UAC1 full-speed; usbfs; 48000 Hz; " DU_PLATFORM_VERSION "; " DU_ARCH;
#undef DU_ARCH
#undef DU_PLATFORM_VERSION
#undef DU_STRINGIFY
#undef DU_STRINGIFY_IMPL
}

} // extern C

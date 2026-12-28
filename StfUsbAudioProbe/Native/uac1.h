#pragma once

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

namespace dualusb {

// This intentionally supports the two known DragonFly USB Audio Class 1 devices,
// not arbitrary USB DACs. A refused descriptor must be inspected before adding it.
constexpr int kSampleRate = 48000;
constexpr int kUsbFullSpeed = 2;
constexpr int kPacketFrames = 8; // Eight 1 ms packets per output URB.
constexpr int kOutputUrbs = 8;   // About 64 ms of queued output.
constexpr int kFeedbackUrbs = 4;

struct FeatureUnit {
    int id = 0;
    int source_id = 0;
    // Element 0 is master; elements 1/2, when present, are left/right.
    std::vector<uint32_t> controls;
};

struct Format {
    int vid = 0;
    int pid = 0;
    int configuration = 0;
    int control_interface = -1;
    int stream_interface = -1;
    int alternate_setting = 0;
    int rate = kSampleRate;
    int channels = 2;
    int subframe_bytes = 0;
    int bits = 0;
    int out_endpoint = 0;
    int feedback_endpoint = 0;
    int max_packet_bytes = 0;
    int feedback_packet_bytes = 0;
    int feedback_interval = 0;
    bool rate_control = false;
    int terminal_link = 0;
    FeatureUnit feature;
    // Gain metadata is optional for inherited playback. An unsupported graph
    // is reported here without changing selection of the existing PCM stream.
    std::string feature_error;
    int frame_bytes() const { return channels * subframe_bytes; }
};

// Input is exactly one device descriptor and its active configuration descriptor.
// Throws std::runtime_error on truncated, ambiguous or unsupported descriptors.
Format select_format(const std::vector<uint8_t>& device,
                     const std::vector<uint8_t>& configuration,
                     int speed, int rate = kSampleRate);
std::string descriptor_hex(const std::vector<uint8_t>& data);
std::string json_escape(const std::string& value);

struct GainControl {
    int unit = 0;
    int channel = 0;
    int selector = 0; // 1=mute, 2=volume
    int target = 0;   // mute byte or signed 1/256 dB volume
};

// Enumerate only controls actually advertised on the verified playback path.
// Volume controls precede mute controls. This does not require volume support.
std::vector<GainControl> enumerate_gain_controls(const Format& format);
// Controlled tests require master volume or both channel volumes. The requested
// finite gain must be <=0 dB; 0x8000 is reserved for inherited silence, not a
// finite requested level. Channel volumes become unity when master gain exists.
std::vector<GainControl> make_gain_plan(const Format& format, double volume_db);

class PacketClock {
public:
    explicit PacketClock(int max_frames);
    bool accept_feedback(const uint8_t* data, size_t count);
    int next_frames();
    double samples_per_frame() const;
    uint64_t accepted() const { return accepted_; }
    uint64_t rejected() const { return rejected_; }
private:
    int max_frames_;
    uint32_t q14_ = 48u << 14;
    uint32_t fraction_ = 0;
    uint64_t accepted_ = 0;
    uint64_t rejected_ = 0;
};

class Tone {
public:
    Tone(const Format& format, int frequency, double dbfs,
         int channel_mask, int duration_ms);
    // A stop is a 20 ms fade in newly generated data; already queued data plays
    // first. The transport drains until the last nonzero frame has completed.
    void request_stop();
    void write_frames(uint8_t* destination, int frame_count);
    uint64_t frame_position() const { return position_; }
    uint64_t finish_frame() const { return finish_frame_; }
    bool past_finish() const { return position_ >= finish_frame_; }
private:
    Format format_;
    int frequency_;
    int channel_mask_;
    double amplitude_;
    double phase_ = 0.0;
    uint64_t position_ = 0;
    uint64_t finish_frame_;
    uint64_t fade_frames_ = kSampleRate / 50; // 20 ms
};

} // namespace dualusb

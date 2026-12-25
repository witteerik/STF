// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.
#pragma once

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

namespace stfusb {

constexpr int kUsbFullSpeed = 2;
constexpr int kPacketFrames = 8; // Eight 1 ms packets per output URB.
constexpr int kOutputUrbs = 8;   // About 64 ms of queued USB output.
constexpr int kFeedbackUrbs = 4;

struct FeatureUnit {
    int id = 0;
    int source_id = 0;
    std::vector<uint32_t> controls; // master only, or master/left/right as advertised
};

struct Format {
    int vid = 0;
    int pid = 0;
    int configuration = 0;
    int control_interface = -1;
    int stream_interface = -1;
    int alternate_setting = 0;
    int rate = 0;
    int channels = 2;
    int subframe_bytes = 0;
    int bits = 0;
    int out_endpoint = 0;
    int feedback_endpoint = 0;
    int max_packet_bytes = 0;
    int feedback_packet_bytes = 0;
    int feedback_interval = 0;
    int terminal_link = 0;
    bool rate_control = false;
    FeatureUnit feature;
    int frame_bytes() const { return channels * subframe_bytes; }
};

Format select_format(const std::vector<uint8_t>& device,
                     const std::vector<uint8_t>& configuration,
                     int speed, int rate);
std::string descriptor_hex(const std::vector<uint8_t>& data);
std::string json_escape(const std::string& value);

struct GainControl {
    int unit = 0;
    int channel = 0;
    int selector = 0; // UAC1 MUTE_CONTROL=1, VOLUME_CONTROL=2
    int target = 0;   // mute byte or signed 1/256 dB volume
};

// Set requested gain at master, with secondary channel gains at 0 dB. If there
// is no master gain, both left and right must expose volume and get the requested
// value. A compact master-only descriptor has no per-channel controls to access.
// Every exposed mute control is unmuted. Reject ambiguous/unsupported paths.
std::vector<GainControl> make_gain_plan(const Format& format, double volume_db);

class PacketClock {
public:
    PacketClock(int rate, int max_frames);
    bool accept_feedback(const uint8_t* data, size_t count);
    int next_frames();
    double samples_per_frame() const;
    uint64_t accepted() const { return accepted_; }
    uint64_t rejected() const { return rejected_; }
private:
    int rate_;
    int max_frames_;
    uint32_t q14_;
    uint32_t fraction_ = 0;
    uint64_t accepted_ = 0;
    uint64_t rejected_ = 0;
};

// Bounded stereo FIFO; Session serializes callers with its queue mutex. Operations
// never allocate. Input validation happens before any samples are committed.
class PcmFifo {
public:
    explicit PcmFifo(int capacity_frames);
    int capacity() const { return capacity_; }
    int size() const { return size_; }
    int free_frames() const { return capacity_ - size_; }
    bool push(const float* stereo, int frames);
    void pop(float* stereo, int frames);
    void clear();
private:
    std::vector<float> samples_;
    int capacity_;
    int size_ = 0;
    int read_ = 0;
    int write_ = 0;
};

// Signed little-endian PCM conversion only. No level scaling beyond the exact
// normalized-float to integer representation, no dither, fade, SRC or gain.
void pack_pcm(const float* stereo, uint8_t* output, int frames, const Format& format);

} // namespace stfusb

// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.
#include "uac1.h"

#include <algorithm>
#include <cmath>
#include <iomanip>
#include <limits>
#include <map>
#include <set>
#include <sstream>
#include <stdexcept>

namespace stfusb {
namespace {

uint16_t le16(const uint8_t* p) {
    return static_cast<uint16_t>(p[0] | (static_cast<uint16_t>(p[1]) << 8));
}
uint32_t le24(const uint8_t* p) {
    return p[0] | (static_cast<uint32_t>(p[1]) << 8) |
           (static_cast<uint32_t>(p[2]) << 16);
}
[[noreturn]] void reject(const std::string& why) {
    throw std::runtime_error(why);
}
struct Endpoint {
    int address = 0;
    int attributes = 0;
    int maximum = 0;
    int interval = 0;
    int sync_address = 0;
    bool rate_control = false;
};
struct Alternate {
    int number = -1;
    int setting = 0;
    int protocol = -1;
    bool pcm = false;
    bool format_seen = false;
    bool rate_supported = false;
    bool fixed_rate = false;
    int channels = 0;
    int bytes = 0;
    int bits = 0;
    int terminal_link = 0;
    std::vector<Endpoint> endpoints;
};

struct Entity {
    int type = 0;
    int id = 0;
    int source = 0;
    int channels = 0;
    FeatureUnit feature;
};

FeatureUnit playback_feature(const std::map<int, Entity>& entities, int terminal_link) {
    const auto input = entities.find(terminal_link);
    if (input == entities.end() || input->second.type != 2 || input->second.channels != 2)
        reject("AudioStreaming terminal link does not identify a stereo USB input terminal.");
    int selected_feature = 0;
    for (const auto& entry : entities) {
        if (entry.second.type != 3) continue;
        std::set<int> visited;
        std::vector<int> features;
        int current = entry.first;
        while (current != terminal_link && current != 0) {
            if (!visited.insert(current).second) reject("Cycle in the AudioControl entity graph.");
            auto node = entities.find(current);
            if (node == entities.end()) break;
            if (node->second.type == 6) features.push_back(current);
            else if (node->second.type != 3) break;
            current = node->second.source;
        }
        if (current != terminal_link) continue;
        if (features.size() != 1)
            reject("The playback path must have exactly one standard UAC1 Feature Unit for deterministic hardware gain.");
        if (selected_feature != 0 && selected_feature != features.front())
            reject("Multiple output paths use different Feature Units; hardware gain mapping is ambiguous.");
        selected_feature = features.front();
    }
    if (selected_feature == 0)
        reject("No supported UAC1 volume Feature Unit connects the selected USB stream to an output terminal.");
    const auto& feature = entities.at(selected_feature).feature;
    if (feature.controls.size() != 1 && feature.controls.size() != 3)
        reject("The playback Feature Unit must describe either master-only or master, left and right controls.");
    return feature;
}

} // namespace

Format select_format(const std::vector<uint8_t>& device,
                     const std::vector<uint8_t>& configuration,
                     int speed, int rate) {
    if (device.size() != 18 || device[0] != 18 || device[1] != 1)
        reject("Malformed USB device descriptor.");
    const int vid = le16(&device[8]);
    const int pid = le16(&device[10]);
    if (vid != 0x21b4 || (pid != 0x0083 && pid != 0x0085))
        reject("Only AudioQuest DragonFly Black (21b4:0083) and Cobalt (21b4:0085) are supported.");
    if (speed != kUsbFullSpeed)
        reject("This backend supports full-speed USB (12 Mbit/s) UAC1 only.");
    if (rate != 44100 && rate != 48000 && rate != 88200 && rate != 96000)
        reject("Supported native sample rates are 44100, 48000, 88200 and 96000 Hz; no implicit resampling is performed.");
    if (configuration.size() < 9 || configuration[0] < 9 || configuration[1] != 2)
        reject("Malformed configuration descriptor.");
    if (le16(&configuration[2]) != configuration.size())
        reject("Configuration length does not match wTotalLength.");

    std::vector<Alternate> alternates;
    std::map<int, int> control_for_stream;
    std::map<int, std::map<int, Entity>> entities;
    int interface_number = -1, interface_class = -1, subclass = -1;
    int protocol = -1, alternate_index = -1, endpoint_index = -1;
    bool saw_uac1 = false;

    for (size_t offset = 0; offset < configuration.size();) {
        if (configuration.size() - offset < 2)
            reject("Truncated USB descriptor header.");
        const uint8_t* d = configuration.data() + offset;
        const size_t length = d[0];
        if (length < 2 || length > configuration.size() - offset)
            reject("Invalid USB descriptor bLength.");
        const int type = d[1];
        if (type == 4) {
            if (length < 9) reject("Truncated interface descriptor.");
            interface_number = d[2];
            interface_class = d[5];
            subclass = d[6];
            protocol = d[7];
            alternate_index = -1;
            endpoint_index = -1;
            if (interface_class == 1 && subclass == 2 && d[3] > 0) {
                Alternate a;
                a.number = d[2];
                a.setting = d[3];
                a.protocol = protocol;
                alternates.push_back(a);
                alternate_index = static_cast<int>(alternates.size()) - 1;
            }
        } else if (type == 0x24 && interface_class == 1) {
            if (length < 3) reject("Truncated class-specific interface descriptor.");
            const int subtype = d[2];
            if (subclass == 1 && subtype == 1) {
                if (length < 8) reject("Truncated AudioControl header.");
                if (protocol != 0 || le16(d + 3) != 0x0100)
                    reject("Only USB Audio Class 1.0 is supported.");
                if (length < static_cast<size_t>(8 + d[7]))
                    reject("Truncated AudioControl interface collection.");
                saw_uac1 = true;
                for (int n = 0; n < d[7]; ++n) {
                    const int as = d[8 + n];
                    auto existing = control_for_stream.find(as);
                    if (existing != control_for_stream.end() && existing->second != interface_number)
                        reject("Ambiguous AudioControl interface collection.");
                    control_for_stream[as] = interface_number;
                }
            } else if (subclass == 1 && subtype >= 2 && subtype <= 8) {
                if (length < 4 || d[3] == 0) reject("Invalid AudioControl entity ID.");
                Entity node;
                node.type = subtype;
                node.id = d[3];
                if (subtype == 2) {
                    if (length < 12) reject("Truncated UAC1 input terminal.");
                    node.channels = d[7];
                } else if (subtype == 3) {
                    if (length < 9) reject("Truncated UAC1 output terminal.");
                    node.source = d[7];
                } else if (subtype == 6) {
                    if (length < 8) reject("Truncated UAC1 Feature Unit.");
                    const int control_size = d[5];
                    if (control_size < 1 || control_size > 4 || (length - 7) % control_size != 0)
                        reject("Invalid Feature Unit bControlSize or length.");
                    const size_t count = (length - 7) / control_size;
                    if (count < 1 || count > 33) reject("Invalid Feature Unit channel-control count.");
                    node.source = d[4];
                    node.feature.id = node.id;
                    node.feature.source_id = node.source;
                    for (size_t channel = 0; channel < count; ++channel) {
                        uint32_t controls = 0;
                        for (int byte = 0; byte < control_size; ++byte)
                            controls |= static_cast<uint32_t>(d[6 + channel * control_size + byte]) << (8 * byte);
                        node.feature.controls.push_back(controls);
                    }
                }
                if (!entities[interface_number].emplace(node.id, node).second)
                    reject("Duplicate AudioControl entity ID.");
            } else if (subclass == 2 && alternate_index >= 0) {
                Alternate& a = alternates[alternate_index];
                if (subtype == 1) {
                    if (length < 7) reject("Truncated AudioStreaming general descriptor.");
                    a.pcm = le16(d + 5) == 1;
                    a.terminal_link = d[3];
                } else if (subtype == 2) {
                    if (length < 8) reject("Truncated Type I audio format descriptor.");
                    if (d[3] == 1) {
                        if (a.format_seen) reject("Duplicate audio format descriptor.");
                        a.format_seen = true;
                        a.channels = d[4];
                        a.bytes = d[5];
                        a.bits = d[6];
                        if (d[7] == 0) {
                            if (length < 14) reject("Truncated continuous sample-rate descriptor.");
                            const uint32_t lo = le24(d + 8), hi = le24(d + 11);
                            a.rate_supported = lo <= static_cast<uint32_t>(rate) &&
                                               static_cast<uint32_t>(rate) <= hi;
                            a.fixed_rate = lo == static_cast<uint32_t>(rate) && hi == lo;
                        } else {
                            if (length < static_cast<size_t>(8 + 3 * d[7]))
                                reject("Truncated discrete sample-rate descriptor.");
                            for (int n = 0; n < d[7]; ++n)
                                if (le24(d + 8 + n * 3) == static_cast<uint32_t>(rate))
                                    a.rate_supported = true;
                            a.fixed_rate = d[7] == 1 && a.rate_supported;
                        }
                    }
                }
            }
        } else if (type == 5 && alternate_index >= 0) {
            if (length < 7) reject("Truncated endpoint descriptor.");
            Endpoint e;
            e.address = d[2];
            if ((e.address & 0x0f) == 0 || (e.address & 0x70) != 0)
                reject("Invalid non-control endpoint address.");
            for (const auto& previous : alternates[alternate_index].endpoints)
                if (previous.address == e.address) reject("Duplicate endpoint address in alternate setting.");
            e.attributes = d[3];
            const auto raw_maximum = le16(d + 4);
            if ((raw_maximum & 0xf800u) != 0)
                reject("Unexpected high-bandwidth endpoint on a full-speed device.");
            e.maximum = raw_maximum;
            e.interval = d[6];
            e.sync_address = length >= 9 ? d[8] : 0;
            alternates[alternate_index].endpoints.push_back(e);
            endpoint_index = static_cast<int>(alternates[alternate_index].endpoints.size()) - 1;
        } else if (type == 0x25 && alternate_index >= 0 && endpoint_index >= 0) {
            if (length < 4) reject("Truncated class-specific endpoint descriptor.");
            if (d[2] == 1)
                alternates[alternate_index].endpoints[endpoint_index].rate_control = (d[3] & 1u) != 0;
        }
        offset += length;
    }
    if (!saw_uac1) reject("No UAC1 AudioControl header was found.");

    Format chosen;
    int best_score = -1;
    for (const Alternate& a : alternates) {
        if (a.protocol != 0 || !a.pcm || !a.format_seen || !a.rate_supported || a.channels != 2)
            continue;
        if (a.bytes < 2 || a.bytes > 4 || a.bits > a.bytes * 8 ||
            (a.bits != 16 && a.bits != 24 && a.bits != 32)) continue;
        auto ac = control_for_stream.find(a.number);
        if (ac == control_for_stream.end()) continue;
        std::vector<const Endpoint*> outs, ins;
        for (const auto& e : a.endpoints) {
            if ((e.attributes & 3) != 1) continue;
            if ((e.address & 0x80) != 0) ins.push_back(&e);
            else outs.push_back(&e);
        }
        if (outs.size() != 1) continue;
        const Endpoint& out = *outs[0];
        if ((out.attributes & 0x0c) != 4 || out.interval != 1) continue;
        if (!out.rate_control && !a.fixed_rate) continue;
        const Endpoint* feedback = nullptr;
        // These DragonFlys advertise 0x05 on their feedback endpoint, rather
        // than the usual feedback-usage 0x11. A matching bSynchAddress takes
        // precedence; otherwise require exactly one small ISO IN endpoint.
        if (out.sync_address != 0) {
            for (const auto* e : ins)
                if (e->address == out.sync_address) feedback = e;
        } else if (ins.size() == 1) {
            feedback = ins[0];
        }
        if (!feedback || feedback->maximum != 3 || feedback->interval != 1) continue;
        if (out.maximum < (rate / 1000 + 1) * a.bytes * a.channels || out.maximum > 1023)
            continue;
        const int score = (a.bytes == 3 && a.bits == 24 ? 100 : a.bits);
        if (score <= best_score) continue;
        best_score = score;
        chosen.rate = rate;
        chosen.vid = vid;
        chosen.pid = pid;
        chosen.configuration = configuration[5];
        chosen.control_interface = ac->second;
        chosen.stream_interface = a.number;
        chosen.alternate_setting = a.setting;
        chosen.channels = a.channels;
        chosen.subframe_bytes = a.bytes;
        chosen.bits = a.bits;
        chosen.out_endpoint = out.address;
        chosen.feedback_endpoint = feedback->address;
        chosen.max_packet_bytes = out.maximum;
        chosen.feedback_packet_bytes = feedback->maximum;
        chosen.feedback_interval = feedback->interval;
        chosen.rate_control = out.rate_control;
        chosen.terminal_link = a.terminal_link;
    }
    if (best_score < 0)
        reject("No supported stereo UAC1 asynchronous output at the requested rate with a 3-byte explicit feedback endpoint was found.");
    chosen.feature = playback_feature(entities[chosen.control_interface], chosen.terminal_link);
    (void)make_gain_plan(chosen, 0.0); // Validate that deterministic unity gain can be addressed.
    return chosen;
}

std::string descriptor_hex(const std::vector<uint8_t>& data) {
    static constexpr char hex[] = "0123456789ABCDEF";
    std::string out;
    out.reserve(data.size() * 3);
    for (size_t i = 0; i < data.size(); ++i) {
        if (i != 0) out += ' ';
        out += hex[data[i] >> 4];
        out += hex[data[i] & 15];
    }
    return out;
}

std::string json_escape(const std::string& value) {
    std::ostringstream s;
    s << '"';
    for (unsigned char c : value) {
        if (c == '"' || c == '\\') s << '\\' << static_cast<char>(c);
        else if (c == '\n') s << "\\n";
        else if (c == '\r') s << "\\r";
        else if (c == '\t') s << "\\t";
        else if (c < 0x20) s << "\\u00" << std::hex << std::setw(2) << std::setfill('0') << static_cast<int>(c) << std::dec;
        else s << static_cast<char>(c);
    }
    s << '"';
    return s.str();
}

std::vector<GainControl> make_gain_plan(const Format& format, double volume_db) {
    if (!std::isfinite(volume_db) || volume_db < -128.0 || volume_db > 32767.0 / 256.0)
        reject("Requested USB hardware volume is outside the UAC1 signed 1/256 dB range.");
    const double units = volume_db * 256.0;
    if (std::abs(units - std::round(units)) > 1e-6)
        reject("Requested USB hardware volume must be an exact multiple of 1/256 dB.");
    const int requested = static_cast<int>(std::llround(units));
    const auto& feature = format.feature;
    if (feature.id <= 0 || (feature.controls.size() != 1 && feature.controls.size() != 3))
        reject("A stereo UAC1 Feature Unit is required for hardware gain control.");
    const bool master_volume = (feature.controls[0] & 2u) != 0;
    if (!master_volume && (feature.controls.size() != 3 ||
        (feature.controls[1] & 2u) == 0 || (feature.controls[2] & 2u) == 0))
        reject("The DAC must expose either master volume or both left and right channel volumes.");
    std::vector<GainControl> plan;
    for (int channel = 0; channel < static_cast<int>(feature.controls.size()); ++channel) {
        if ((feature.controls[channel] & 2u) == 0) continue;
        const int target = master_volume && channel != 0 ? 0 : requested;
        plan.push_back({feature.id, channel, 2, target});
    }
    for (int channel = 0; channel < static_cast<int>(feature.controls.size()); ++channel)
        if ((feature.controls[channel] & 1u) != 0)
            plan.push_back({feature.id, channel, 1, 0});
    return plan;
}

PacketClock::PacketClock(int rate, int max_frames)
    : rate_(rate), max_frames_(max_frames),
      q14_(static_cast<uint32_t>(std::llround(static_cast<double>(rate) * 16384.0 / 1000.0))) {
    if (rate < 44100 || rate > 96000 || max_frames < (rate + 999) / 1000 || max_frames > 512)
        reject("Invalid audio rate or endpoint packet capacity.");
}

bool PacketClock::accept_feedback(const uint8_t* data, size_t count) {
    if (!data || count != 3) { ++rejected_; return false; }
    const uint32_t value = le24(data);
    const double samples = value / 16384.0;
    const double nominal = rate_ / 1000.0;
    if (samples < nominal - 0.5 || samples > nominal + 0.5 || std::ceil(samples) > max_frames_) {
        ++rejected_;
        return false;
    }
    q14_ = value;
    ++accepted_;
    return true;
}

int PacketClock::next_frames() {
    const uint32_t accumulated = fraction_ + q14_;
    const int frames = static_cast<int>(accumulated >> 14);
    fraction_ = accumulated & 0x3fffu;
    if (frames < 1 || frames > max_frames_) reject("Packet clock exceeds endpoint capacity.");
    return frames;
}

double PacketClock::samples_per_frame() const { return q14_ / 16384.0; }

PcmFifo::PcmFifo(int capacity_frames) : capacity_(capacity_frames) {
    if (capacity_frames < 1 || capacity_frames > 2000000)
        reject("Invalid PCM FIFO capacity.");
    samples_.resize(static_cast<size_t>(capacity_frames) * 2);
}

bool PcmFifo::push(const float* stereo, int frames) {
    if (frames < 0 || frames > capacity_ || (frames != 0 && !stereo))
        reject("Invalid PCM write size or pointer.");
    for (int i = 0; i < frames * 2; ++i)
        if (!std::isfinite(stereo[i]) || stereo[i] < -1.0f || stereo[i] > 1.0f)
            reject("USB PCM samples must be finite values in [-1,1]; no automatic limiter or attenuation is applied.");
    if (frames > free_frames()) return false;
    const int first = std::min(frames, capacity_ - write_);
    if (first != 0) std::copy_n(stereo, first * 2, samples_.data() + write_ * 2);
    if (frames > first) std::copy_n(stereo + first * 2, (frames - first) * 2, samples_.data());
    write_ = (write_ + frames) % capacity_;
    size_ += frames;
    return true;
}

void PcmFifo::pop(float* stereo, int frames) {
    if (frames < 0 || frames > size_ || (frames != 0 && !stereo))
        reject("Invalid PCM FIFO read.");
    const int first = std::min(frames, capacity_ - read_);
    if (first != 0) std::copy_n(samples_.data() + read_ * 2, first * 2, stereo);
    if (frames > first) std::copy_n(samples_.data(), (frames - first) * 2, stereo + first * 2);
    read_ = (read_ + frames) % capacity_;
    size_ -= frames;
}

void PcmFifo::clear() { size_ = read_ = write_ = 0; }

void pack_pcm(const float* stereo, uint8_t* output, int frames, const Format& format) {
    if (frames < 0 || (frames != 0 && (!stereo || !output)) || format.channels != 2 ||
        format.subframe_bytes < 2 || format.subframe_bytes > 4 ||
        (format.bits != 16 && format.bits != 24 && format.bits != 32) ||
        format.bits > format.subframe_bytes * 8)
        reject("Invalid normalized-float to USB PCM conversion.");
    const int64_t minimum = -(int64_t{1} << (format.bits - 1));
    const int64_t maximum = (int64_t{1} << (format.bits - 1)) - 1;
    const int padding = format.subframe_bytes * 8 - format.bits;
    for (int i = 0; i < frames * 2; ++i) {
        const float input = stereo[i];
        if (!std::isfinite(input) || input < -1.0f || input > 1.0f)
            reject("Invalid PCM sample reached the USB packet converter.");
        // Normalized signed PCM uses 2^(bits-1), so PCM16/24 values converted
        // to float by the application round-trip exactly. Only +1.0 needs the
        // conventional one-code saturation at the positive integer endpoint.
        const int64_t quantized = input == 1.0f ? maximum :
            static_cast<int64_t>(std::llround(static_cast<double>(input) * -static_cast<double>(minimum)));
        const uint32_t packed = static_cast<uint32_t>(quantized) << padding;
        for (int byte = 0; byte < format.subframe_bytes; ++byte)
            *output++ = static_cast<uint8_t>(packed >> (byte * 8));
    }
}

} // namespace stfusb

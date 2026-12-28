#include "uac1.h"

#include <algorithm>
#include <cmath>
#include <iomanip>
#include <limits>
#include <map>
#include <set>
#include <sstream>
#include <stdexcept>

namespace dualusb {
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
    int terminal_type = 0;
    FeatureUnit feature;
};

// Adapted from the production USB player's descriptor-derived graph parser.
// Keep this independent of PCM selection so missing gain metadata does not
// disable the existing inherited-volume diagnostic.
FeatureUnit playback_feature(const std::vector<uint8_t>& configuration,
                             int control_interface, int terminal_link) {
    std::map<int, Entity> entities;
    bool selected_control = false;
    for (size_t offset = 0; offset < configuration.size();) {
        if (configuration.size() - offset < 2) reject("Truncated gain descriptor header.");
        const uint8_t* d = configuration.data() + offset;
        const size_t length = d[0];
        if (length < 2 || length > configuration.size() - offset)
            reject("Invalid gain descriptor length.");
        if (d[1] == 4) {
            if (length < 9) reject("Truncated gain interface descriptor.");
            selected_control = d[2] == control_interface && d[3] == 0 &&
                               d[5] == 1 && d[6] == 1 && d[7] == 0;
        } else if (selected_control && d[1] == 0x24) {
            if (length < 3) reject("Truncated AudioControl entity descriptor.");
            const int subtype = d[2];
            if (subtype >= 2 && subtype <= 8) {
                if (length < 4 || d[3] == 0) reject("Invalid AudioControl entity ID.");
                Entity node;
                node.type = subtype;
                node.id = d[3];
                if (subtype == 2) {
                    if (length < 12) reject("Truncated UAC1 input terminal.");
                    node.terminal_type = le16(d + 4);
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
                    if (count < 1 || count > 33) reject("Invalid Feature Unit control count.");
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
                if (!entities.emplace(node.id, node).second)
                    reject("Duplicate AudioControl entity ID.");
            }
        }
        offset += length;
    }
    const auto input = entities.find(terminal_link);
    if (input == entities.end() || input->second.type != 2 ||
        input->second.terminal_type != 0x0101 || input->second.channels != 2)
        reject("AudioStreaming terminal link does not identify a stereo USB streaming input terminal.");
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
            reject("The playback path must have exactly one standard UAC1 Feature Unit for gain control.");
        if (selected_feature != 0 && selected_feature != features.front())
            reject("Multiple output paths use different Feature Units; hardware gain mapping is ambiguous.");
        selected_feature = features.front();
    }
    if (selected_feature == 0)
        reject("No supported UAC1 Feature Unit connects the selected USB stream to an output terminal.");
    const auto& feature = entities.at(selected_feature).feature;
    if (feature.controls.size() != 1 && feature.controls.size() != 3)
        reject("The playback Feature Unit must describe master-only or master, left and right controls.");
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
        reject("This diagnostic supports full-speed USB (12 Mbit/s) UAC1 only.");
    if (rate != kSampleRate)
        reject("This diagnostic supports 48000 Hz only.");
    if (configuration.size() < 9 || configuration[0] < 9 || configuration[1] != 2)
        reject("Malformed configuration descriptor.");
    if (le16(&configuration[2]) != configuration.size())
        reject("Configuration length does not match wTotalLength.");

    std::vector<Alternate> alternates;
    std::map<int, int> control_for_stream;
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
        reject("No supported 48 kHz stereo UAC1 asynchronous output with a 3-byte explicit feedback endpoint was found.");
    try {
        chosen.feature = playback_feature(configuration, chosen.control_interface, chosen.terminal_link);
    } catch (const std::runtime_error& e) {
        chosen.feature_error = e.what();
    }
    return chosen;
}

std::vector<GainControl> enumerate_gain_controls(const Format& format) {
    const auto& feature = format.feature;
    if (!format.feature_error.empty()) reject(format.feature_error);
    if (feature.id <= 0 || (feature.controls.size() != 1 && feature.controls.size() != 3))
        reject("A verified stereo UAC1 Feature Unit is required for hardware controls.");
    std::vector<GainControl> controls;
    for (int selector : {2, 1}) {
        const uint32_t bit = selector == 2 ? 2u : 1u;
        for (int channel = 0; channel < static_cast<int>(feature.controls.size()); ++channel)
            if ((feature.controls[channel] & bit) != 0)
                controls.push_back({feature.id, channel, selector, 0});
    }
    if (controls.empty()) reject("The playback Feature Unit advertises no volume or mute controls.");
    return controls;
}

std::vector<GainControl> make_gain_plan(const Format& format, double volume_db) {
    if (!std::isfinite(volume_db) || volume_db <= -128.0 || volume_db > 0.0)
        reject("Diagnostic USB hardware gain must be finite, greater than -128 dB and at most 0 dB.");
    const double units = volume_db * 256.0;
    if (std::abs(units - std::round(units)) > 1e-6)
        reject("USB hardware gain must be an exact multiple of 1/256 dB.");
    auto plan = enumerate_gain_controls(format);
    const auto& feature = format.feature;
    const bool master_volume = (feature.controls[0] & 2u) != 0;
    if (!master_volume && (feature.controls.size() != 3 ||
        (feature.controls[1] & 2u) == 0 || (feature.controls[2] & 2u) == 0))
        reject("Controlled playback requires master volume or both left and right channel volumes.");
    const int requested = static_cast<int>(std::llround(units));
    for (auto& control : plan)
        if (control.selector == 2)
            control.target = master_volume && control.channel != 0 ? 0 : requested;
    return plan;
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

PacketClock::PacketClock(int max_frames) : max_frames_(max_frames) {
    if (max_frames < 49 || max_frames > 512)
        reject("Invalid audio endpoint packet capacity.");
}

bool PacketClock::accept_feedback(const uint8_t* data, size_t count) {
    if (!data || count != 3) { ++rejected_; return false; }
    const uint32_t value = le24(data);
    // Full-speed UAC1: unsigned 10.14 samples per 1 ms USB frame. Reject
    // malformed/uninitialised values; never interpret this as byte counts.
    const double samples = value / 16384.0;
    if (samples < 47.5 || samples > 48.5 || std::ceil(samples) > max_frames_) {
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

Tone::Tone(const Format& format, int frequency, double dbfs,
           int channel_mask, int duration_ms)
    : format_(format), frequency_(frequency), channel_mask_(channel_mask),
      amplitude_(std::pow(10.0, dbfs / 20.0)),
      finish_frame_(static_cast<uint64_t>(kSampleRate) * duration_ms / 1000) {
    if (format.rate != kSampleRate || format.channels != 2 || format.subframe_bytes < 2 ||
        format.subframe_bytes > 4 || format.bits < 16 || format.bits > 32 ||
        format.bits > format.subframe_bytes * 8)
        reject("Unsupported PCM format.");
    if (frequency < 100 || frequency > 4000)
        reject("Test tone must be between 100 and 4000 Hz.");
    if (!std::isfinite(dbfs) || dbfs < -90.0 || dbfs > -30.0)
        reject("Digital test level must be between -90 and -30 dBFS peak.");
    if (channel_mask < 1 || channel_mask > 3)
        reject("Channel selection must be left, right, or both.");
    if (duration_ms < 1000 || duration_ms > 30000)
        reject("Test duration must be between 1 and 30 seconds.");
}

void Tone::request_stop() {
    finish_frame_ = std::min(finish_frame_, position_ + fade_frames_);
}

void Tone::write_frames(uint8_t* destination, int frame_count) {
    if (!destination || frame_count < 0) reject("Invalid PCM destination.");
    constexpr double pi = 3.1415926535897932384626433832795;
    const double increment = 2.0 * pi * frequency_ / kSampleRate;
    const int64_t maximum = (int64_t{1} << (format_.bits - 1)) - 1;
    const int padding = format_.subframe_bytes * 8 - format_.bits;
    for (int frame = 0; frame < frame_count; ++frame, ++position_) {
        double envelope = 0.0;
        if (position_ < finish_frame_) {
            const double ramp_in = std::min(1.0, static_cast<double>(position_) / fade_frames_);
            const double ramp_out = std::min(1.0, static_cast<double>(finish_frame_ - 1 - position_) / fade_frames_);
            // Raised cosine reduces discontinuities at both ends of a ramp.
            const double ramp = std::min(ramp_in, ramp_out);
            envelope = 0.5 - 0.5 * std::cos(pi * ramp);
        }
        const int64_t sample = static_cast<int64_t>(std::llround(
            std::sin(phase_) * amplitude_ * envelope * static_cast<double>(maximum)));
        // Convert through unsigned arithmetic: left-shifting negative signed
        // values is undefined in C++, but two's-complement packing is exact.
        const uint32_t packed = static_cast<uint32_t>(sample) << padding;
        for (int channel = 0; channel < 2; ++channel) {
            const uint32_t value = (channel_mask_ & (1 << channel)) ? packed : 0;
            for (int byte = 0; byte < format_.subframe_bytes; ++byte)
                *destination++ = static_cast<uint8_t>(value >> (byte * 8));
        }
        phase_ += increment;
        if (phase_ >= 2.0 * pi) phase_ -= 2.0 * pi;
    }
}

} // namespace dualusb

#include "uac1.h"
#include "fixtures.h"

#include <cmath>
#include <functional>
#include <iostream>
#include <limits>
#include <stdexcept>
#include <string>
#include <vector>

namespace {
int checks = 0;
void check(bool value, const std::string& message) {
    ++checks;
    if (!value) throw std::runtime_error(message);
}
void rejected(const std::function<void()>& test, const std::string& message) {
    bool threw = false;
    try { test(); } catch (const std::runtime_error&) { threw = true; }
    check(threw, message);
}
int32_t pcm24(const uint8_t* p) {
    uint32_t v = p[0] | (uint32_t{p[1]} << 8) | (uint32_t{p[2]} << 16);
    if (v & 0x800000) v |= 0xff000000;
    return static_cast<int32_t>(v);
}
} // namespace

int main() {
    try {
        using namespace dualusb;
        const auto device = fixtures::device();
        const auto config = fixtures::configuration();
        const Format f = select_format(device, config, 2);
        check(f.vid == 0x21b4 && f.pid == 0x83, "Black IDs");
        check(f.channels == 2 && f.subframe_bytes == 3 && f.bits == 24, "24-bit stereo discovery");
        check(f.control_interface == 0 && f.stream_interface == 1 && f.alternate_setting == 1, "Interface discovery");
        check(f.out_endpoint == 1 && f.feedback_endpoint == 0x81 && f.max_packet_bytes == 588, "Endpoint discovery");
        check(f.rate_control, "Frequency control discovery");
        check(f.terminal_link == 1 && f.feature.id == 2 && f.feature.source_id == 1 &&
              f.feature.controls == std::vector<uint32_t>({3,0,0}),
              "Synthetic playback topology preserves advertised Feature Unit controls");
        const auto photo = select_format(fixtures::cobalt_photo_device(),
                                         fixtures::cobalt_photo_configuration(),2);
        check(photo.terminal_link == 9 && photo.feature.id == 5 && photo.feature.source_id == 9 &&
              photo.feature.controls == std::vector<uint32_t>({3}),
              "Actual Cobalt photo discovers IT9 -> master-only FU5 -> OT2");
        const auto photo_plan = make_gain_plan(photo,0.0);
        check(photo_plan.size() == 2 && photo_plan[0].unit == 5 && photo_plan[0].channel == 0 &&
              photo_plan[0].selector == 2 && photo_plan[0].target == 0 &&
              photo_plan[1].unit == 5 && photo_plan[1].channel == 0 &&
              photo_plan[1].selector == 1 && photo_plan[1].target == 0,
              "Master-only gain plan sets volume before unmute without inventing channel controls");
        const auto missing_feature = select_format(device,fixtures::configuration_without_feature(),2);
        check(missing_feature.bits == 24 && missing_feature.feature.id == 0 &&
              !missing_feature.feature_error.empty(),
              "Missing gain topology preserves supported streaming with explicit metadata");
        rejected([&]{make_gain_plan(missing_feature,0.0);},
                 "Controlled gain refuses an undiscovered Feature Unit");
        auto bad_feature = fixtures::cobalt_photo_configuration();
        bad_feature[fixtures::find(bad_feature,0x24,6)+5] = 0;
        const auto malformed_feature = select_format(fixtures::cobalt_photo_device(),bad_feature,2);
        check(malformed_feature.bits == 24 && malformed_feature.feature.id == 0 &&
              !malformed_feature.feature_error.empty(),
              "Malformed gain metadata does not discard an otherwise valid streaming format");
        rejected([&]{make_gain_plan(malformed_feature,0.0);},
                 "Controlled gain refuses malformed gain metadata");
        auto gain_format = f;
        gain_format.feature.controls = {1};
        const auto mute_only = enumerate_gain_controls(gain_format);
        check(mute_only.size() == 1 && mute_only[0].channel == 0 && mute_only[0].selector == 1,
              "Inherited snapshot can enumerate a mute-only Feature Unit");
        rejected([&]{make_gain_plan(gain_format,0.0);},"Controlled gain requires advertised volume");
        gain_format.feature.controls = {0,2,2};
        const auto stereo_gain = make_gain_plan(gain_format,-0.5);
        check(stereo_gain.size() == 2 && stereo_gain[0].channel == 1 && stereo_gain[1].channel == 2 &&
              stereo_gain[0].selector == 2 && stereo_gain[1].selector == 2 &&
              stereo_gain[0].target == -128 && stereo_gain[1].target == -128,
              "Per-channel-only gain plan addresses exactly the advertised stereo controls");
        rejected([&]{make_gain_plan(photo,0.5);},"Controlled gain never requests amplification");
        rejected([&]{make_gain_plan(photo,-128.0);},"Do not treat the USB silence sentinel as a finite target");
        rejected([&]{make_gain_plan(photo,-1.0/1024);},"Require exact 1/256 dB target representation");
        rejected([&]{make_gain_plan(photo,std::numeric_limits<double>::quiet_NaN());},"Reject nonfinite hardware gain");
        check(select_format(fixtures::device(0x85), config, 2).pid == 0x85, "Cobalt IDs");
        auto modified = config;
        const auto out = fixtures::find(modified, 5, 1);
        modified[out + 8] = 0;
        check(select_format(device, modified, 2).feedback_endpoint == 0x81, "Single-IN fallback for DragonFly 0x05 feedback usage");
        for (size_t length = 0; length < config.size(); ++length) {
            std::vector<uint8_t> truncated(config.begin(), config.begin() + length);
            rejected([&] { select_format(device, truncated, 2); }, "Reject every truncated prefix");
        }
        modified = config; modified[9] = 0;
        rejected([&] { select_format(device, modified, 2); }, "Reject zero bLength");
        modified = config; modified[out + 2] = 0;
        rejected([&] { select_format(device, modified, 2); }, "Reject endpoint zero");
        modified = config; modified[fixtures::find(modified,5,0x81) + 2] = 1;
        rejected([&] { select_format(device, modified, 2); }, "Reject duplicate endpoint address");
        modified = config; modified[fixtures::find(modified,0x25,1) + 3] = 0;
        rejected([&] { select_format(device, modified, 2); }, "Reject variable-rate format without frequency control");
        modified = config; modified[out + 4] = 32; modified[out + 5] = 0;
        rejected([&] { select_format(device, modified, 2); }, "Reject undersized audio endpoint");
        rejected([&] { select_format(fixtures::device(0x84), config, 2); }, "Reject untested product ID");
        rejected([&] { select_format(device, config, 3); }, "Reject high-speed USB interpretation");
        rejected([&] { select_format(device, config, 2, 44100); }, "Reject unimplemented sample rate");

        PacketClock clock(98);
        int64_t total = 0;
        for (int i = 0; i < 10000; ++i) total += clock.next_frames();
        check(total == 480000, "Nominal sample count over 10 s");
        const uint32_t raw = (48u << 14) + 2048; // 48.125 samples/frame
        const uint8_t feedback[] {static_cast<uint8_t>(raw),static_cast<uint8_t>(raw >> 8),static_cast<uint8_t>(raw >> 16)};
        check(clock.accept_feedback(feedback,3), "Accept 10.14 feedback");
        total = 0;
        int plus_one = 0;
        for (int i = 0; i < 8000; ++i) { const int n = clock.next_frames(); total += n; if (n == 49) ++plus_one; }
        check(total == 385000 && plus_one == 1000, "Feedback changes integer packet sizes without accumulating drift");
        const uint8_t zeros[]{0,0,0};
        check(!clock.accept_feedback(zeros,3) && !clock.accept_feedback(feedback,2), "Reject zero/truncated feedback");
        check(clock.accepted() == 1 && clock.rejected() == 2, "Feedback counters");
        check(std::abs(clock.samples_per_frame()-48.125)<1e-8, "Rejected values do not change clock");

        Tone tone(f,500,-60,1,1000);
        std::vector<uint8_t> pcm(48000 * 6);
        tone.write_frames(pcm.data(),48000);
        int max_sample = 0;
        long double sine = 0, cosine = 0;
        constexpr long double pi = 3.1415926535897932384626433832795L;
        for (int frame = 0; frame < 48000; ++frame) {
            const int sample = pcm24(&pcm[frame*6]);
            max_sample = std::max(max_sample,std::abs(sample));
            if (frame > 2000 && frame < 46000) {
                sine += sample*std::sin(2*pi*500*frame/48000);
                cosine += sample*std::cos(2*pi*500*frame/48000);
            }
            check(pcm24(&pcm[frame*6+3])==0,"Unselected channel is digitally silent");
        }
        check(max_sample <= 8389 && max_sample >= 8380,"-60 dBFS peak bound");
        check(pcm24(pcm.data()) == 0 && pcm24(&pcm[47999*6]) == 0,"Raised-cosine start/end ramps");
        check(std::abs(sine) > 1e8 && std::abs(cosine) < std::abs(sine)*0.001,"500 Hz signal phase and frequency");
        check(tone.past_finish(),"Finite tone completed");
        tone.write_frames(pcm.data(),1000);
        for (int i=0;i<6000;++i) check(pcm[i]==0,"Silence after finite duration");
        Tone manual(f,1000,-60,3,30000);
        manual.write_frames(pcm.data(),256);
        manual.request_stop();
        check(manual.finish_frame()==1216,"Manual stop creates 20 ms fade");
        manual.write_frames(pcm.data(),2000);
        for(int i=1200*6;i<2000*6;++i) check(pcm[i]==0,"Silence after manual stop");
        rejected([&]{Tone invalid(f,500,0,1,1000);},"Enforce native amplitude ceiling");
        rejected([&]{Tone invalid(f,500,std::numeric_limits<double>::quiet_NaN(),1,1000);},"Reject NaN level");
        rejected([&]{Tone invalid(f,500,-60,1,30001);},"Enforce duration ceiling");
        rejected([&]{Tone invalid(f,500,-60,0,1000);},"Reject invalid channel mask");
        check(json_escape("a\n\"\\") == "\"a\\n\\\"\\\\\"","JSON escaping");
        std::cout << "PASS: " << checks << " descriptor, feedback, PCM and limit checks.\n";
        return 0;
    } catch (const std::exception& e) {
        std::cerr << "FAIL: " << e.what() << '\n';
        return 1;
    }
}

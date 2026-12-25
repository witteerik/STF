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

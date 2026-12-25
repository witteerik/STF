#include "uac1.h"
#include "fixtures.h"

#include <algorithm>
#include <cmath>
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
template<class F> void rejected(F test, const std::string& message) {
    bool threw = false;
    try { test(); } catch (const std::runtime_error&) { threw = true; }
    check(threw, message);
}
} // namespace

int main() {
    try {
        using namespace stfusb;
        const auto device = fixtures::device();
        const auto config = fixtures::configuration();
        const Format f = select_format(device,config,2,48000);
        check(f.vid == 0x21b4 && f.pid == 0x83 && f.rate == 48000,"Black identity/rate");
        check(f.channels == 2 && f.subframe_bytes == 3 && f.bits == 24,"24-bit stereo discovery");
        check(f.control_interface == 0 && f.stream_interface == 1 && f.alternate_setting == 1,"Audio interfaces only");
        check(f.out_endpoint == 1 && f.feedback_endpoint == 0x81 && f.max_packet_bytes == 588,"DragonFly endpoint layout");
        check(f.feature.id == 2 && f.feature.source_id == 1 && f.feature.controls.size() == 3,"Feature Unit graph resolution");
        for (const int rate : {44100,48000,88200,96000})
            check(select_format(fixtures::device(0x85),config,2,rate).rate == rate,"Every advertised native rate");
        const auto cobalt_config=fixtures::cobalt_photo_configuration();
        check(cobalt_config.size()==152,"Photo Cobalt configuration matches its exact wTotalLength");
        for (const int rate : {44100,48000,88200,96000}) {
            const auto cobalt=select_format(fixtures::cobalt_photo_device(),cobalt_config,2,rate);
            check(cobalt.pid==0x85 && cobalt.channels==2 && cobalt.bits==24 && cobalt.subframe_bytes==3 &&
                  cobalt.max_packet_bytes==588 && cobalt.feedback_packet_bytes==3 &&
                  cobalt.out_endpoint==1 && cobalt.feedback_endpoint==129,"Real Cobalt photo PCM/endpoints parsed");
            check(cobalt.terminal_link==9 && cobalt.feature.id==5 && cobalt.feature.source_id==9 &&
                  cobalt.feature.controls==std::vector<uint32_t>{3},"Real Cobalt photo master-only gain graph parsed");
            const auto gain=make_gain_plan(cobalt,-6.0);
            check(gain.size()==2 && gain[0].unit==5 && gain[0].channel==0 && gain[0].selector==2 && gain[0].target==-1536 &&
                  gain[1].unit==5 && gain[1].channel==0 && gain[1].selector==1 && gain[1].target==0,
                  "Master-only gain accesses only the two actually advertised master controls");
        }
        auto master_only=select_format(fixtures::cobalt_photo_device(),cobalt_config,2,48000);
        master_only.feature.controls={1};
        rejected([&]{make_gain_plan(master_only,0.0);},"Master-only mute without volume cannot establish hardware gain");
        master_only.feature.controls={3,2};
        rejected([&]{make_gain_plan(master_only,0.0);},"Two control blocks remain unsupported instead of inventing a right channel");
        auto modified = config;
        const auto out = fixtures::find(modified,5,1);
        const auto feature = fixtures::find(modified,0x24,6);
        const auto output = fixtures::find(modified,0x24,3);
        modified[out + 8] = 0;
        check(select_format(device,modified,2,48000).feedback_endpoint == 0x81,"Unique IN fallback for nonstandard feedback usage");
        for (size_t length = 0; length < config.size(); ++length) {
            std::vector<uint8_t> truncated(config.begin(),config.begin()+length);
            rejected([&]{select_format(device,truncated,2,48000);},"Every truncated prefix rejected");
        }
        modified = config; modified[9] = 0;
        rejected([&]{select_format(device,modified,2,48000);},"Zero descriptor length");
        modified = config; modified[out+2] = 0;
        rejected([&]{select_format(device,modified,2,48000);},"Endpoint zero");
        modified = config; modified[fixtures::find(modified,5,0x81)+2] = 1;
        rejected([&]{select_format(device,modified,2,48000);},"Duplicate endpoint address");
        modified = config; modified[fixtures::find(modified,0x25,1)+3] = 0;
        rejected([&]{select_format(device,modified,2,48000);},"Multirate endpoint without rate control");
        modified = config; modified[out+4] = 32; modified[out+5] = 0;
        rejected([&]{select_format(device,modified,2,48000);},"Insufficient endpoint packet capacity");
        modified = config; modified[feature+4] = 2;
        rejected([&]{select_format(device,modified,2,48000);},"Feature Unit self-cycle");
        modified = config; modified[feature+3] = 1;
        rejected([&]{select_format(device,modified,2,48000);},"Duplicate entity IDs");
        modified = config; modified[feature+5] = 0;
        rejected([&]{select_format(device,modified,2,48000);},"Invalid control bitmap size");
        modified = config; modified[output+7] = 1;
        rejected([&]{select_format(device,modified,2,48000);},"Output path bypassing gain controls");
        modified = config; modified[feature+6] = 0;
        rejected([&]{select_format(device,modified,2,48000);},"No hardware volume control");
        modified = config; modified[feature+6] = 0; modified[feature+7] = 2;
        rejected([&]{select_format(device,modified,2,48000);},"Only one channel has volume");
        modified[feature+8] = 2;
        const auto channel_gain = make_gain_plan(select_format(device,modified,2,48000),-6.0);
        check(channel_gain.size() == 2 && channel_gain[0].channel == 1 && channel_gain[1].channel == 2 &&
              channel_gain[0].target == -1536 && channel_gain[1].target == -1536,"Per-channel gain without master");
        modified = config; modified[feature+7] = 3; modified[feature+8] = 3;
        const auto master_and_channels = make_gain_plan(select_format(device,modified,2,48000),-12.5);
        check(master_and_channels.size() == 6 && master_and_channels[0].target == -3200 &&
              master_and_channels[1].target == 0 && master_and_channels[2].target == 0,"Master gain avoids double attenuation");
        check(master_and_channels[3].selector == 1 && master_and_channels[3].target == 0 &&
              master_and_channels[4].target == 0 && master_and_channels[5].target == 0,"All exposed mutes are unmuted");
        rejected([&]{make_gain_plan(f,0.1);},"Unrepresentable UAC1 gain rejected");
        rejected([&]{make_gain_plan(f,std::numeric_limits<double>::quiet_NaN());},"Nonfinite hardware gain rejected");
        rejected([&]{select_format(fixtures::device(0x84),config,2,48000);},"Untested device model rejected");
        rejected([&]{select_format(device,config,3,48000);},"High-speed interpretation rejected");
        rejected([&]{select_format(device,config,2,32000);},"Unimplemented rate rejected");

        for (const int rate : {44100,48000,88200,96000}) {
            PacketClock clock(rate,98);
            int64_t total = 0;
            for (int i=0;i<10000;++i) total += clock.next_frames();
            check(std::abs(total - int64_t{rate}*10) <= 1,"Packet clock nominal fractional rate");
        }
        PacketClock clock(48000,98);
        const uint32_t raw = (48u<<14)+2048;
        const uint8_t feedback[]{static_cast<uint8_t>(raw),static_cast<uint8_t>(raw>>8),static_cast<uint8_t>(raw>>16)};
        check(clock.accept_feedback(feedback,3),"Valid UAC1 10.14 feedback");
        int64_t total = 0;
        for (int i=0;i<8000;++i) total += clock.next_frames();
        check(total == 385000,"Feedback changes packet length, never sample contents");
        const uint8_t zero[]{0,0,0};
        check(!clock.accept_feedback(zero,3) && !clock.accept_feedback(feedback,2),"Malformed feedback rejected");
        check(clock.accepted()==1 && clock.rejected()==2,"Feedback counters");

        PcmFifo fifo(5);
        const float input[]{0.125f,-0.125f,0.25f,-0.25f,0.375f,-0.375f,0.5f,-0.5f,1.0f,-1.0f};
        float output_samples[10]{};
        check(fifo.push(input,4) && fifo.size()==4,"FIFO initial write");
        check(!fifo.push(input,2) && fifo.size()==4,"FIFO backpressure is all-or-nothing");
        fifo.pop(output_samples,3);
        check(std::equal(input,input+6,output_samples),"FIFO preserves stereo sample order");
        check(fifo.push(input,4),"FIFO wrapping write");
        fifo.pop(output_samples,5);
        check(output_samples[0]==0.5f && output_samples[1]==-0.5f &&
              std::equal(input,input+8,output_samples+2),"FIFO wrap preserves samples");
        const float bad[]{0.1f, std::numeric_limits<float>::quiet_NaN()};
        rejected([&]{fifo.push(bad,1);},"NaN PCM rejected atomically");
        const float overload[]{1.01f,0};
        rejected([&]{fifo.push(overload,1);},"Overload rejected instead of hidden limiting");
        check(fifo.size()==0,"Invalid writes do not modify FIFO");
        check(fifo.push(input,5),"Full capacity available after wrap");
        fifo.clear(); check(fifo.size()==0 && fifo.free_frames()==5,"Flush clears all queued PCM");

        std::vector<uint8_t> pcm(30);
        pack_pcm(input,pcm.data(),5,f);
        for (int i=0;i<10;++i) {
            const int32_t expected = input[i] == 1.0f ? 8388607 : static_cast<int32_t>(std::llround(input[i]*8388608.0));
            check(fixtures::pcm24(pcm.data()+i*3)==expected,"Packed 24-bit values preserve full scale and channels");
        }
        Format padded = f; padded.subframe_bytes=4;
        pcm.resize(40); pack_pcm(input,pcm.data(),5,padded);
        for (int i=0;i<10;++i) {
            check(pcm[i*4]==0,"Padded PCM has zero unused low bits");
            check(fixtures::pcm24(pcm.data()+i*4+1)==
                (input[i]==1.0f?8388607:static_cast<int32_t>(std::llround(input[i]*8388608.0))),"24-in-32 left alignment");
        }
        Format pcm16=f; pcm16.bits=16; pcm16.subframe_bytes=2;
        // Every possible PCM16 code must round-trip via normalized float without
        // attenuation, rounding to a neighbouring source value, or channel swap.
        std::vector<float> all16(65536*2);
        for (int i=0;i<65536;++i) all16[i*2]=all16[i*2+1]=(i-32768)/32768.0f;
        pcm.resize(65536*4); pack_pcm(all16.data(),pcm.data(),65536,pcm16);
        for (int i=0;i<65536;++i) {
            const uint16_t code=static_cast<uint16_t>(i-32768);
            check(pcm[i*4]==static_cast<uint8_t>(code) && pcm[i*4+1]==static_cast<uint8_t>(code>>8) &&
                  pcm[i*4+2]==pcm[i*4] && pcm[i*4+3]==pcm[i*4+1],"All PCM16 samples round-trip exactly");
        }
        check(json_escape("a\n\"\\") == "\"a\\n\\\"\\\\\"","JSON escaping");
        std::cout << "PASS: " << checks << " descriptor, hardware-gain graph, feedback, FIFO and PCM checks.\n";
        return 0;
    } catch (const std::exception& e) { std::cerr << "FAIL: " << e.what() << '\n'; return 1; }
}

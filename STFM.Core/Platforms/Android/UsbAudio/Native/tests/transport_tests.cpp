#include "stfusb.h"
#include "fixtures.h"

#include <linux/usbdevice_fs.h>
#include <sys/ioctl.h>
#include <sys/resource.h>
#include <fcntl.h>
#include <poll.h>
#include <unistd.h>

#include <algorithm>
#include <array>
#include <chrono>
#include <cmath>
#include <cstdarg>
#include <cstring>
#include <deque>
#include <iostream>
#include <map>
#include <memory>
#include <mutex>
#include <stdexcept>
#include <string>
#include <thread>
#include <vector>

namespace {
using Clock = std::chrono::steady_clock;
struct Pending { usbdevfs_urb* urb; Clock::time_point due; bool cancelled = false; };
struct Device {
    std::vector<uint8_t> descriptor;
    std::vector<uint8_t> config = fixtures::configuration();
    std::deque<Pending> pending;
    std::vector<int32_t> audio;
    Clock::time_point next_out{}, next_in{};
    int claimed = 0, rate = 48000, port = 1, feature_unit = 2;
    int volume = -12*256, mute = 1;
    int volume_min = -96*256, volume_max = 0, volume_resolution = 256;
    int fail_submission_after = -1;
    bool kernel_bound = true;
    bool topology_unavailable = false;
    bool bandwidth_failure = false;
    bool gain_readback_failure = false;
    bool gain_restore_failure = false;
    bool gain_failure_consumed = false;
    bool no_feedback = false;
    bool short_output = false;
    bool unplugged = false;
    bool closed_with_pending = false;
    bool reconnect_before_release = false;
    uint64_t submissions = 0, cancellations = 0, reaps = 0, connects = 0, control_writes = 0;
};
std::mutex device_mutex;
std::map<int,std::shared_ptr<Device>> descriptors;
int next_fd = 20000, next_port = 1;
int checks = 0;

void check(bool value, const std::string& message) {
    ++checks;
    if (!value) throw std::runtime_error(message);
}
std::pair<int,std::shared_ptr<Device>> make_device(int product = 0x83) {
    auto device = std::make_shared<Device>();
    device->descriptor = fixtures::device(product);
    std::lock_guard<std::mutex> guard(device_mutex);
    device->port = next_port++;
    const int fd = next_fd++;
    descriptors[fd] = device;
    return {fd,device};
}
void cancel(Device& device, usbdevfs_urb* target = nullptr) {
    for (auto& pending : device.pending)
        if (!target || target == pending.urb) {
            pending.cancelled = true;
            pending.due = Clock::now();
        }
}
std::string status(void* handle) {
    std::array<char,16384> json{};
    check(stfusb_status(handle,json.data(),json.size())==0,"Native status succeeds");
    return json.data();
}
StfUsbStats stats(void* handle) {
    StfUsbStats result{};
    check(stfusb_get_stats(handle,&result,sizeof(result))==0,"Native stats ABI succeeds");
    check(result.abi_version==STFUSB_ABI_VERSION && result.struct_bytes==112,"Stats ABI version/size");
    return result;
}
std::string close_session(void* handle) {
    std::array<char,16384> json{};
    check(stfusb_close(handle,json.data(),json.size())==0,"Native final report succeeds");
    return json.data();
}
void wait_error(void* handle, int timeout_ms = 2500) {
    const auto deadline = Clock::now()+std::chrono::milliseconds(timeout_ms);
    while (Clock::now()<deadline) {
        if(stats(handle).state==STFUSB_ERROR) return;
        std::this_thread::sleep_for(std::chrono::milliseconds(5));
    }
    throw std::runtime_error("Native worker did not report the expected error.");
}
void* open_session(int fd, int rate=48000, int capacity=12000, double gain=0.0) {
    std::array<char,16384> error{};
    void* handle=nullptr;
    const int result=stfusb_open(fd,rate,capacity,gain,&handle,error.data(),error.size());
    check(result==0 && handle!=nullptr,std::string("Open: ")+error.data());
    // Managed code transfers final-file-reference ownership identically.
    ::close(fd);
    return handle;
}
std::vector<float> pcm(int frames,float left=0.25f,float right=-0.5f) {
    std::vector<float> result(static_cast<size_t>(frames)*2);
    for(int i=0;i<frames;++i){result[i*2]=left;result[i*2+1]=right;}
    return result;
}
void prime(void* handle,int frames=4800,float left=0.25f,float right=-0.5f) {
    const auto samples=pcm(frames,left,right);
    check(stfusb_write(handle,samples.data(),frames)==frames,"PCM write accepts complete block");
}
void verify_cleanup(const Device& d,bool restored=true) {
    check((d.submissions==0 || d.cancellations>0) && d.reaps==d.submissions,"Every submitted URB is reaped after cancel");
    check(!d.closed_with_pending && d.claimed==0 && d.connects==1,"Final fd and audio claims released");
    check(!d.reconnect_before_release,"Driver reattach follows release of both interfaces");
    if(restored) check(d.volume==-12*256 && d.mute==1,"Saved hardware volume and mute restored");
}
} // namespace

extern "C" int __real_ioctl(int,unsigned long,...);
extern "C" int __real_fcntl(int,int,...);
extern "C" int __real_close(int);
extern "C" int __real_poll(pollfd*,nfds_t,int);
extern "C" int __real_setpriority(__priority_which_t,id_t,int);

extern "C" int __wrap_fcntl(int fd,int command,...) {
    va_list args;va_start(args,command);int value=va_arg(args,int);va_end(args);
    std::lock_guard<std::mutex> guard(device_mutex);
    const auto found=descriptors.find(fd);
    if(found==descriptors.end()) return __real_fcntl(fd,command,value);
    if(command!=F_DUPFD_CLOEXEC){errno=EINVAL;return-1;}
    const int duplicate=next_fd++;
    descriptors[duplicate]=found->second;
    return duplicate;
}
extern "C" int __wrap_close(int fd) {
    std::lock_guard<std::mutex> guard(device_mutex);
    const auto found=descriptors.find(fd);
    if(found==descriptors.end()) return __real_close(fd);
    const auto device=found->second;
    descriptors.erase(found);
    bool remains=false;
    for(const auto& item:descriptors) if(item.second==device) remains=true;
    if(!remains && !device->pending.empty()) {
        device->closed_with_pending=true;
        device->pending.clear();
    }
    return 0;
}
extern "C" int __wrap_ioctl(int fd,unsigned long request,...) {
    void* argument=nullptr;
    if(request!=USBDEVFS_GET_SPEED) {
        va_list args;va_start(args,request);argument=va_arg(args,void*);va_end(args);
    }
    std::lock_guard<std::mutex> guard(device_mutex);
    const auto found=descriptors.find(fd);
    if(found==descriptors.end()) return __real_ioctl(fd,request,argument);
    Device& d=*found->second;
    if(request==USBDEVFS_GET_SPEED) return 2;
    if(request==USBDEVFS_CONNINFO_EX(sizeof(usbdevfs_conninfo_ex))) {
        if(d.topology_unavailable){errno=ENOTTY;return-1;}
        auto* info=static_cast<usbdevfs_conninfo_ex*>(argument);
        info->size=sizeof(*info);info->busnum=1;info->devnum=fd;info->speed=2;
        info->num_ports=2;info->ports[0]=1;info->ports[1]=static_cast<uint8_t>(d.port);return 0;
    }
    if(request==USBDEVFS_CONTROL) {
        auto* transfer=static_cast<usbdevfs_ctrltransfer*>(argument);
        if(d.unplugged){errno=ENODEV;return-1;}
        if(transfer->bRequestType==0x80 && transfer->bRequest==6) {
            const auto& data=(transfer->wValue>>8)==1?d.descriptor:d.config;
            const auto count=std::min(data.size(),static_cast<size_t>(transfer->wLength));
            std::memcpy(transfer->data,data.data(),count);return static_cast<int>(count);
        }
        if(transfer->bRequestType==0x80 && transfer->bRequest==8) {
            static_cast<uint8_t*>(transfer->data)[0]=1;return 1;
        }
        if(transfer->bRequestType==0x22 && transfer->bRequest==1) {
            const auto* data=static_cast<uint8_t*>(transfer->data);
            d.rate=data[0]|(data[1]<<8)|(data[2]<<16);return 3;
        }
        if(transfer->bRequestType==0xa2 && transfer->bRequest==0x81) {
            auto* data=static_cast<uint8_t*>(transfer->data);
            for(int byte=0;byte<3;++byte)data[byte]=static_cast<uint8_t>(d.rate>>(byte*8));
            return 3;
        }
        if(transfer->bRequestType==0xa1 || transfer->bRequestType==0x21) {
            if(transfer->wIndex!=(d.feature_unit<<8) || (transfer->wValue&0xff)!=0 || d.claimed!=3){errno=EINVAL;return-1;}
            const int selector=transfer->wValue>>8;
            const int length=selector==1?1:2;
            if((selector!=1 && selector!=2) || transfer->wLength!=length){errno=EINVAL;return-1;}
            auto* data=static_cast<uint8_t*>(transfer->data);
            if(transfer->bRequestType==0x21 && transfer->bRequest==1) {
                const int raw=data[0]|(length==2?(data[1]<<8):0);
                const int value=length==2 && (raw&0x8000)?raw-65536:raw;
                if(selector==2 && value==-12*256 && d.gain_restore_failure){errno=EIO;return-1;}
                if(selector==1)d.mute=value;else d.volume=value;
                ++d.control_writes;return length;
            }
            int value=0;
            if(transfer->bRequest==0x81) {
                value=selector==1?d.mute:d.volume;
                if(selector==2 && d.gain_readback_failure && !d.gain_failure_consumed && d.control_writes>0) {
                    --value;d.gain_failure_consumed=true;
                }
            } else if(selector==2 && transfer->bRequest==0x82)value=d.volume_min;
            else if(selector==2 && transfer->bRequest==0x83)value=d.volume_max;
            else if(selector==2 && transfer->bRequest==0x84)value=d.volume_resolution;
            else {errno=EINVAL;return-1;}
            const auto raw=static_cast<uint16_t>(value);data[0]=static_cast<uint8_t>(raw);
            if(length==2)data[1]=static_cast<uint8_t>(raw>>8);
            return length;
        }
        errno=EINVAL;return-1;
    }
    if(request==USBDEVFS_GETDRIVER) {
        if(!d.kernel_bound){errno=ENODATA;return-1;}
        std::strcpy(static_cast<usbdevfs_getdriver*>(argument)->driver,"snd-usb-audio");return 0;
    }
    if(request==USBDEVFS_DISCONNECT_CLAIM) {
        auto* claim=static_cast<usbdevfs_disconnect_claim*>(argument);
        if(claim->interface>1 || claim->flags!=USBDEVFS_DISCONNECT_CLAIM_IF_DRIVER ||
           std::strcmp(claim->driver,"snd-usb-audio")!=0){errno=EPERM;return-1;}
        d.kernel_bound=false;d.claimed|=1<<claim->interface;return 0;
    }
    if(request==USBDEVFS_SETINTERFACE) {
        auto* interface=static_cast<usbdevfs_setinterface*>(argument);
        if(interface->interface!=1){errno=EINVAL;return-1;}
        if(interface->altsetting>0 && d.bandwidth_failure){errno=ENOSPC;return-1;}
        return 0;
    }
    if(request==USBDEVFS_SUBMITURB) {
        if(d.unplugged){errno=ENODEV;return-1;}
        if(d.fail_submission_after>=0 && d.submissions>=static_cast<uint64_t>(d.fail_submission_after)){errno=ENOSPC;return-1;}
        auto* urb=static_cast<usbdevfs_urb*>(argument);
        auto& next=(urb->endpoint&0x80)?d.next_in:d.next_out;
        next=std::max(next,Clock::now())+std::chrono::milliseconds(urb->number_of_packets);
        d.pending.push_back({urb,next,false});++d.submissions;return 0;
    }
    if(request==USBDEVFS_DISCARDURB) {
        cancel(d,static_cast<usbdevfs_urb*>(argument));++d.cancellations;return 0;
    }
    if(request==USBDEVFS_REAPURBNDELAY) {
        auto completed=d.pending.end();
        for(auto it=d.pending.begin();it!=d.pending.end();++it)
            if(it->due<=Clock::now() && (completed==d.pending.end() || it->due<completed->due)) completed=it;
        if(completed==d.pending.end()){errno=d.unplugged?ENODEV:EAGAIN;return-1;}
        auto* urb=completed->urb;
        urb->status=completed->cancelled?-ENOENT:0;
        size_t offset=0;
        for(int i=0;i<urb->number_of_packets;++i) {
            auto& packet=urb->iso_frame_desc[i];
            packet.status=0;packet.actual_length=packet.length;
            auto* data=static_cast<uint8_t*>(urb->buffer)+offset;
            if(urb->endpoint&0x80) {
                const uint32_t feedback=d.no_feedback?0:static_cast<uint32_t>(std::llround(d.rate*16384.0/1000));
                for(int byte=0;byte<3;++byte)data[byte]=static_cast<uint8_t>(feedback>>(8*byte));
            } else if(d.short_output) packet.actual_length=0;
            else if(!completed->cancelled)
                for(unsigned int byte=0;byte+2<packet.length;byte+=3)d.audio.push_back(fixtures::pcm24(data+byte));
            offset+=packet.length;
        }
        *static_cast<void**>(argument)=urb;
        d.pending.erase(completed);++d.reaps;return 0;
    }
    if(request==USBDEVFS_RELEASEINTERFACE) {
        d.claimed&=~(1<<*static_cast<unsigned int*>(argument));cancel(d);return 0;
    }
    if(request==USBDEVFS_IOCTL) {
        auto* call=static_cast<usbdevfs_ioctl*>(argument);
        if(call->ioctl_code==USBDEVFS_CONNECT) {
            if(d.claimed)d.reconnect_before_release=true;
            d.kernel_bound=true;++d.connects;return 0;
        }
    }
    errno=EINVAL;return-1;
}
extern "C" int __wrap_poll(pollfd* fds,nfds_t count,int timeout) {
    {
        std::lock_guard<std::mutex> guard(device_mutex);
        if(count!=1 || descriptors.find(fds[0].fd)==descriptors.end())return __real_poll(fds,count,timeout);
    }
    std::this_thread::sleep_for(std::chrono::milliseconds(std::min(timeout,2)));
    fds[0].revents=POLLOUT;return 1;
}
extern "C" int __wrap_setpriority(__priority_which_t,id_t,int){return 0;}

int main() {
    try {
        {
            auto [fd,d]=make_device();std::array<char,65536> json{};
            check(stfusb_probe(fd,48000,json.data(),json.size())==0,"Read-only probe succeeds");
            const std::string text=json.data();
            check(text.find("\"physical_port\":\"1-1.1\"")!=std::string::npos,"Stable topology excludes transient device address");
            check(text.find("\"supported_rates\":[44100,48000,88200,96000]")!=std::string::npos,"Probe reports advertised rates");
            check(d->claimed==0 && d->submissions==0 && d->control_writes==0,"Probe does not claim/change gain/stream");
            d->topology_unavailable=true;
            check(stfusb_probe(fd,48000,json.data(),json.size())==0,"Missing kernel topology does not invent an identity");
            check(std::strstr(json.data(),"\"topology_available\":false")!=nullptr &&
                  std::strstr(json.data(),"\"physical_port\":\"\"")!=nullptr,"Unavailable topology explicitly reported");
            ::close(fd);
        }
        for(const int rate:{44100,48000,88200,96000}) {
            auto [fd,d]=make_device();void* h=open_session(fd,rate,rate/4);
            check(stats(h).state==STFUSB_PAUSED,"Open starts paused");
            check(status(h).find("\"hardware_gain_verified\":true")!=std::string::npos,"Status includes verified hardware gain");
            {std::lock_guard<std::mutex> guard(device_mutex);check(d->volume==0 && d->mute==0,"Gain and mute are known before PCM playback");}
            const int frames=rate/10;
            prime(h,frames);check(stfusb_play(h)==0,"Play after group priming");
            check(stfusb_drain(h,2000)==0,"Finite PCM drains and returns paused");
            const auto s=stats(h);
            check(s.state==STFUSB_PAUSED && s.accepted_frames==static_cast<uint64_t>(frames) &&
                  s.submitted_frames==s.accepted_frames && s.completed_frames==s.accepted_frames,"Source frames are submitted/completed exactly once");
            const auto text=close_session(h);
            check(text.find("\"hardware_gain_restored\":true")!=std::string::npos,"Final report includes gain restoration");
            check(std::count(d->audio.begin(),d->audio.end(),2097152)==frames &&
                  std::count(d->audio.begin(),d->audio.end(),-4194304)==frames,"USB payload contains the application's exact stereo PCM");
            verify_cleanup(*d);
        }
        {
            auto [fd,d]=make_device(0x85);
            d->descriptor=fixtures::cobalt_photo_device();d->config=fixtures::cobalt_photo_configuration();d->feature_unit=5;
            std::array<char,65536> json{};
            check(stfusb_probe(fd,48000,json.data(),json.size())==0,"Actual Cobalt photo descriptor passes the public probe");
            check(std::strstr(json.data(),"\"feature_unit_id\":5")!=nullptr &&
                  std::strstr(json.data(),"\"feature_controls\":[3]")!=nullptr,"Public probe preserves actual master-only metadata");
            void* h=open_session(fd);prime(h,2400);
            check(stfusb_play(h)==0 && stfusb_drain(h,2000)==0,"Actual Cobalt photo descriptor opens, establishes gain and streams PCM in the transport mock");
            const auto text=close_session(h);
            check(text.find("\"unit\":5,\"channel\":0,\"selector\":2")!=std::string::npos &&
                  text.find("\"unit\":5,\"channel\":0,\"selector\":1")!=std::string::npos &&
                  text.find("\"channel\":1")==std::string::npos && text.find("\"channel\":2")==std::string::npos,
                  "Actual master-only descriptor never triggers unadvertised left/right control requests");
            check(std::count(d->audio.begin(),d->audio.end(),2097152)==2400,"Photo-descriptor session transmits arbitrary PCM intact");
            verify_cleanup(*d);
        }
        {
            std::vector<void*> group;std::vector<std::shared_ptr<Device>> devices;
            for(int card=0;card<4;++card){auto [fd,d]=make_device(card==0?0x83:0x85);group.push_back(open_session(fd));devices.push_back(d);}
            for(size_t card=0;card<group.size();++card)prime(group[card],2400,0.125f*static_cast<float>(card+1),-0.25f);
            for(void* h:group)check(stfusb_play(h)==0,"All four independent DACs play");
            for(void* h:group)check(stfusb_drain(h,0)==1,"All group drains are requested before waits");
            for(void* h:group)check(stfusb_drain(h,2000)==0,"Each group member drains");
            for(void* h:group)stfusb_abort(h);
            for(size_t card=0;card<group.size();++card){close_session(group[card]);verify_cleanup(*devices[card]);
                check(std::count(devices[card]->audio.begin(),devices[card]->audio.end(),static_cast<int>((card+1)*1048576))==2400,"Distinct ordered stereo slices reach distinct same-model DACs");}
        }
        {
            auto [fd,d]=make_device();void* h=open_session(fd);prime(h,10000);
            const auto full=pcm(4000);check(stfusb_write(h,full.data(),4000)==0,"Full software FIFO reports backpressure without partial write");
            check(stats(h).accepted_frames==10000,"Rejected block does not advance source counters");
            check(stfusb_play(h)==0,"Play before pause/flush");
            std::this_thread::sleep_for(std::chrono::milliseconds(35));
            check(stfusb_pause_flush(h,2000)==0,"Pause flush cancels in-flight OUT and clears FIFO");
            const auto s=stats(h);check(s.state==STFUSB_PAUSED && s.queued_frames==0 && s.accepted_frames==0 && s.generation==1,"Flush starts a new empty source generation");
            size_t boundary;{std::lock_guard<std::mutex> guard(device_mutex);boundary=d->audio.size();}
            prime(h,2400,0.75f,-0.75f);check(stfusb_play(h)==0 && stfusb_drain(h,2000)==0,"Reprime after flush without instantly draining the FIFO");
            close_session(h);
            check(std::count(d->audio.begin()+boundary,d->audio.end(),2097152)==0,"No flushed PCM leaks into the new generation");
            check(std::count(d->audio.begin()+boundary,d->audio.end(),6291456)==2400,"Replacement PCM reaches output intact");verify_cleanup(*d);
        }
        for(int mode=0;mode<3;++mode) {
            auto [fd,d]=make_device();
            if(mode==0)d->bandwidth_failure=true;
            if(mode==1)d->gain_readback_failure=true;
            std::array<char,16384> error{};void* h=nullptr;
            check(stfusb_open(fd,48000,12000,mode==2?6.0:0.0,&h,error.data(),error.size())<0 && h==nullptr,"Setup failure returns no live handle");
            const std::string text=error.data();
            check(text.find(mode==0?"periodic bandwidth":mode==1?"readback":"outside")!=std::string::npos,"Setup failure has actionable context");
            check(d->submissions==0 && d->claimed==0 && d->volume==-12*256 && d->mute==1,"Failed setup leaves no URBs and restores modified gain");
            ::close(fd);
        }
        {
            auto [fd,d]=make_device();d->gain_readback_failure=true;d->gain_restore_failure=true;
            std::array<char,4096> error{};void* h=nullptr;
            check(stfusb_open(fd,48000,12000,0.0,&h,error.data(),error.size())<0 && h==nullptr,"Failed-open restoration test returns no handle");
            const std::string text=error.data();
            check(text.find("readback did not match")!=std::string::npos &&
                  text.find("Cleanup warning")!=std::string::npos &&
                  text.find("Restoration of the inherited USB hardware gain/mute was not confirmed")!=std::string::npos,
                  "Primary setup failure preserves failed hardware restoration in the same concise error");
            check(d->submissions==0 && d->claimed==0,"Restoration failure still releases interfaces without submitting audio");
            ::close(fd);
        }
        {
            auto [fd,d]=make_device();d->fail_submission_after=3;void* h=open_session(fd);wait_error(h);
            const auto text=close_session(h);check(text.find("periodic bandwidth")!=std::string::npos,"Mid-submission bandwidth failure is visible");verify_cleanup(*d);
        }
        {
            auto [fd,d]=make_device();d->short_output=true;void* h=open_session(fd);wait_error(h);
            const auto text=close_session(h);check(text.find("Short audio OUT packet")!=std::string::npos,"Short USB OUT cannot be reported completed");verify_cleanup(*d);
        }
        {
            auto [fd,d]=make_device();void* h=open_session(fd);
            {std::lock_guard<std::mutex> guard(device_mutex);d->volume=-256;}
            wait_error(h);
            const auto text=close_session(h);
            check(text.find("hardware gain or mute changed")!=std::string::npos,"External gain changes fail closed without rewriting during playback");
            verify_cleanup(*d);
        }
        {
            auto [fd,d]=make_device();d->no_feedback=true;void* h=open_session(fd);prime(h);
            check(stfusb_play(h)<0,"Missing feedback prevents application PCM playback");
            const auto text=close_session(h);check(text.find("No valid UAC1 explicit feedback")!=std::string::npos,"Missing feedback error is explicit");
            check(std::all_of(d->audio.begin(),d->audio.end(),[](int32_t sample){return sample==0;}),"No application samples released before clock confirmation");verify_cleanup(*d);
        }
        {
            auto [fd,d]=make_device();void* h=open_session(fd);prime(h,960);check(stfusb_play(h)==0,"Minimum prime accepted");wait_error(h);
            const auto s=stats(h);check(s.underruns==1 && s.completed_frames<=s.submitted_frames && s.submitted_frames<=s.accepted_frames,"Underrun fails without inventing frames");
            check(close_session(h).find("FIFO underrun")!=std::string::npos,"Underrun remains in final report");verify_cleanup(*d);
        }
        {
            auto [fd,d]=make_device();void* h=open_session(fd);prime(h);check(stfusb_play(h)==0,"Play before unplug");
            {std::lock_guard<std::mutex> guard(device_mutex);d->unplugged=true;cancel(*d);}
            wait_error(h);const auto text=close_session(h);
            check(text.find("\"hardware_gain_restored\":false")!=std::string::npos &&
                  text.find("Restore hardware gain")!=std::string::npos,"Unplug reports inability to restore gain");verify_cleanup(*d,false);
        }
        {
            auto [fd,d]=make_device();void* h=open_session(fd);prime(h);
            char tiny[2]{};check(stfusb_close(h,tiny,sizeof(tiny))==-2,"Close consumes handle even if final JSON buffer is too small");verify_cleanup(*d);
        }
        check(descriptors.empty(),"All original and duplicate file descriptors closed");
        std::cout << "PASS: " << checks << " USBFS mocked PCM, four-device, control, flush/drain, error and ownership checks.\n";
        return 0;
    } catch(const std::exception& e){std::cerr << "FAIL: " << e.what() << '\n';return 1;}
}

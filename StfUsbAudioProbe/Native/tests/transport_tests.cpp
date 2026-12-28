#include "dualusb.h"
#include "fixtures.h"

#include <linux/usbdevice_fs.h>
#include <sys/ioctl.h>
#include <sys/resource.h>
#include <fcntl.h>
#include <poll.h>
#include <unistd.h>

#include <array>
#include <algorithm>
#include <atomic>
#include <chrono>
#include <cmath>
#include <cstdarg>
#include <cstring>
#include <cstdlib>
#include <deque>
#include <fstream>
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
    Clock::time_point next_out{}, next_in{};
    int claimed = 0;
    int feature_unit = 2, advertised_controls = 3;
    int volume = -12*256, mute = 1, original_volume = -12*256, original_mute = 1;
    int volume_min = -96*256, volume_max = 0, volume_resolution = 256;
    int expected_gain = 0;
    unsigned snapshot_fields = 0;
    uint64_t control_reads = 0, control_writes = 0, volume_writes = 0, mute_writes = 0;
    uint64_t output_frames = 0, nonzero_samples = 0, fractional_packets = 0;
    int peak_sample = 0;
    std::vector<int> written_selectors;
    bool controlled_run = false;
    bool volume_verified = false, mute_verified = false;
    bool unexpected_control = false, incomplete_snapshot_at_write = false;
    bool output_before_readback = false, restore_with_pending = false;
    bool gain_reads_unavailable = false, short_gain_read = false;
    bool gain_readback_failure = false, gain_failure_consumed = false;
    bool unmute_changes_volume_once = false, unmute_side_effect_consumed = false;
    bool short_gain_write_once = false, gain_write_failure_consumed = false;
    bool gain_restore_failure = false, gain_restore_readback_failure = false;
    bool restoring_volume_changes_mute = false;
    bool kernel_bound = true;
    bool bandwidth_failure = false;
    int fail_submission_after = -1;
    bool no_feedback = false;
    bool short_output = false;
    bool unplugged = false;
    bool closed_with_pending = false;
    bool reconnect_before_release = false;
    uint64_t submissions = 0, cancellations = 0, reaps = 0, connects = 0;
};
std::mutex mutex;
std::map<int,std::shared_ptr<Device>> descriptors;
int next_fd = 20000;
int checks = 0;

void check(bool value, const std::string& message) {
    ++checks;
    if (!value) throw std::runtime_error(message);
}
void write_snapshot(const char* name,const std::string& json) {
    const char* directory=std::getenv("DUALUSB_TEST_SNAPSHOT_DIRECTORY");
    if(!directory || !*directory)return;
    std::ofstream file(std::string(directory)+"/"+name);
    file<<json<<'\n';
    if(!file)throw std::runtime_error("Could not save requested native-test JSON snapshot.");
}
std::pair<int,std::shared_ptr<Device>> make_device(int product = 0x83) {
    auto device = std::make_shared<Device>();
    device->descriptor = fixtures::device(product);
    std::lock_guard<std::mutex> guard(mutex);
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
    check(du_status(handle,json.data(),json.size())==0,"Native status succeeds");
    return json.data();
}
std::string finish(void* handle) {
    std::array<char,16384> json{};
    check(du_finish(handle,json.data(),json.size())==0,"Native final report succeeds");
    return json.data();
}
void wait_terminal(void* handle, int timeout_ms = 2500) {
    const auto deadline = Clock::now()+std::chrono::milliseconds(timeout_ms);
    while (Clock::now()<deadline) {
        const auto text=status(handle);
        if(text.find("\"state\":\"completed\"")!=std::string::npos ||
           text.find("\"state\":\"error\"")!=std::string::npos) return;
        std::this_thread::sleep_for(std::chrono::milliseconds(10));
    }
    throw std::runtime_error("Native worker did not reach a terminal state.");
}
void* start(int fd, int frequency = 500, int duration = 1000, bool controlled = false,
            double hardware_db = 0.0) {
    std::array<char,16384> error{};
    void* handle=nullptr;
    {
        std::lock_guard<std::mutex> guard(mutex);
        auto& d=*descriptors.at(fd);
        d.controlled_run=controlled;d.expected_gain=static_cast<int>(std::llround(hardware_db*256));
        d.original_volume=d.volume;d.original_mute=d.mute;
    }
    const int result=controlled
        ?du_start_with_gain(fd,48000,frequency,-60,1,duration,1,hardware_db,&handle,error.data(),error.size())
        :du_start(fd,48000,frequency,-60,1,duration,&handle,error.data(),error.size());
    check(result==0 && handle!=nullptr,std::string("Start: ")+error.data());
    // The managed app transfers final-file-reference ownership identically.
    ::close(fd);
    return handle;
}
std::string expect_gain_failure(int fd,const std::shared_ptr<Device>& d,
                               const std::string& context,double hardware_db=0.0,
                               bool restored=true) {
    d->controlled_run=true;d->original_volume=d->volume;d->original_mute=d->mute;
    std::array<char,16384> error{};void* handle=nullptr;
    check(du_start_with_gain(fd,48000,500,-60,1,1000,1,hardware_db,
          &handle,error.data(),error.size())<0 && handle==nullptr,context+": no live handle");
    check(d->submissions==0 && d->claimed==0,context+": no audio and no remaining claims");
    if(restored)check(d->volume==d->original_volume && d->mute==d->original_mute,
                      context+": inherited controls remain/restored exactly");
    check(!d->unexpected_control,context+": only advertised controls addressed");
    ::close(fd);
    return error.data();
}
void verify_gain_cleanup(const Device& d,const std::string& text,bool restored=true) {
    check(d.claimed==0 && !d.closed_with_pending && d.reaps==d.submissions,
          "Controlled session releases claims and reaps every URB");
    check(!d.unexpected_control && !d.incomplete_snapshot_at_write &&
          !d.output_before_readback && !d.restore_with_pending,
          "Control addressing, snapshot, readback and drain ordering are valid");
    check(text.find("\"restore_attempted\":true")!=std::string::npos,
          "Controlled final report records restoration attempt");
    check(text.find(restored?"\"restore_succeeded\":true":"\"restore_succeeded\":false")!=std::string::npos,
          "Controlled final report records restoration outcome");
    if(restored)check(d.volume==d.original_volume && d.mute==d.original_mute,
                      "Saved hardware controls restored exactly");
}
void inspect_output(Device& d,const usbdevfs_urb& urb) {
    if(d.controlled_run && (!d.volume_verified ||
       ((d.advertised_controls&1)!=0 && !d.mute_verified)))
        d.output_before_readback=true;
    unsigned int bytes=0;
    for(int packet=0;packet<urb.number_of_packets;++packet) {
        const auto count=urb.iso_frame_desc[packet].length;
        if(count%6!=0 || (count/6!=48 && count/6!=49))
            throw std::runtime_error("Submitted OUT packet has invalid stereo PCM geometry.");
        if(count/6==49)++d.fractional_packets;
        bytes+=count;
    }
    if(urb.buffer==nullptr || bytes!=static_cast<unsigned int>(urb.buffer_length))
        throw std::runtime_error("Submitted OUT packet lengths do not match the payload buffer.");
    const auto* payload=static_cast<const uint8_t*>(urb.buffer);
    for(unsigned int offset=0;offset<bytes;offset+=6) {
        const int32_t sample=fixtures::pcm24(payload+offset);
        if(fixtures::pcm24(payload+offset+3)!=0 || std::abs(sample)>8389)
            throw std::runtime_error("Submitted OUT PCM violates channel selection or -60 dBFS bound.");
        if(sample!=0)++d.nonzero_samples;
        d.peak_sample=std::max(d.peak_sample,std::abs(sample));
        ++d.output_frames;
    }
}
} // namespace

extern "C" int __real_ioctl(int,unsigned long,...);
extern "C" int __real_fcntl(int,int,...);
extern "C" int __real_close(int);
extern "C" int __real_poll(pollfd*,nfds_t,int);
extern "C" int __real_setpriority(__priority_which_t,id_t,int);

extern "C" int __wrap_fcntl(int fd,int command,...) {
    va_list args;va_start(args,command);int value=va_arg(args,int);va_end(args);
    std::lock_guard<std::mutex> guard(mutex);
    const auto found=descriptors.find(fd);
    if(found==descriptors.end()) return __real_fcntl(fd,command,value);
    if(command!=F_DUPFD_CLOEXEC){errno=EINVAL;return-1;}
    const int duplicate=next_fd++;
    descriptors[duplicate]=found->second;
    return duplicate;
}
extern "C" int __wrap_close(int fd) {
    std::lock_guard<std::mutex> guard(mutex);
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
    std::lock_guard<std::mutex> guard(mutex);
    const auto found=descriptors.find(fd);
    if(found==descriptors.end()) return __real_ioctl(fd,request,argument);
    Device& d=*found->second;
    if(request==USBDEVFS_GET_SPEED) return 2;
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
        if(transfer->bRequestType==0x22 && transfer->bRequest==1) return 3;
        if(transfer->bRequestType==0xa2 && transfer->bRequest==0x81) {
            const uint8_t rate[]{0x80,0xbb,0};std::memcpy(transfer->data,rate,3);return 3;
        }
        if(transfer->bRequestType==0xa1 || transfer->bRequestType==0x21) {
            const int selector=transfer->wValue>>8;
            const int length=selector==1?1:2;
            if(transfer->wIndex!=(d.feature_unit<<8) || (transfer->wValue&0xff)!=0 ||
               d.claimed!=3 || (selector!=1 && selector!=2) ||
               (d.advertised_controls&(1<<(selector-1)))==0 ||
               transfer->wLength!=length || transfer->data==nullptr) {
                d.unexpected_control=true;errno=EINVAL;return-1;
            }
            auto* data=static_cast<uint8_t*>(transfer->data);
            if(transfer->bRequestType==0x21) {
                if(transfer->bRequest!=1){d.unexpected_control=true;errno=EINVAL;return-1;}
                const unsigned required=(d.advertised_controls&1)!=0?31u:30u;
                if(d.control_writes==0 && (d.snapshot_fields&required)!=required)
                    d.incomplete_snapshot_at_write=true;
                const int raw=data[0]|(length==2?(data[1]<<8):0);
                const int value=length==2 && (raw&0x8000)?raw-65536:raw;
                if(selector==1 && value!=0 && value!=1){d.unexpected_control=true;errno=EINVAL;return-1;}
                const bool restoring=selector==2
                    ? d.volume_writes>0 && value==d.original_volume
                    : d.mute_writes>0 && value==d.original_mute;
                if(restoring && !d.pending.empty())d.restore_with_pending=true;
                if(selector==2 && restoring && d.gain_restore_failure){errno=EIO;return-1;}
                if(selector==1){
                    d.mute=value;++d.mute_writes;
                    if(value==0 && d.unmute_changes_volume_once && !d.unmute_side_effect_consumed) {
                        d.volume=-256;d.unmute_side_effect_consumed=true;
                    }
                }
                else {
                    d.volume=value;++d.volume_writes;
                    if(restoring && d.restoring_volume_changes_mute)d.mute=0;
                }
                ++d.control_writes;d.written_selectors.push_back(selector);
                // A short write may still have changed the device. Rollback must
                // restore this control even though SET_CUR did not return success.
                if(d.short_gain_write_once && !d.gain_write_failure_consumed) {
                    d.gain_write_failure_consumed=true;return length-1;
                }
                return length;
            }
            ++d.control_reads;
            if(d.gain_reads_unavailable){errno=EPIPE;return-1;}
            int value=0;unsigned snapshot=0;
            if(transfer->bRequest==0x81) {
                value=selector==1?d.mute:d.volume;snapshot=selector==1?1u:2u;
                if(selector==2 && d.gain_readback_failure && !d.gain_failure_consumed && d.volume_writes>0) {
                    --value;d.gain_failure_consumed=true;
                } else if(selector==2 && d.gain_restore_readback_failure &&
                          d.volume_writes>1 && d.volume==d.original_volume) ++value;
            } else if(selector==2 && transfer->bRequest==0x82){value=d.volume_min;snapshot=4;}
            else if(selector==2 && transfer->bRequest==0x83){value=d.volume_max;snapshot=8;}
            else if(selector==2 && transfer->bRequest==0x84){value=d.volume_resolution;snapshot=16;}
            else {d.unexpected_control=true;errno=EINVAL;return-1;}
            const auto raw=static_cast<uint16_t>(value);
            data[0]=static_cast<uint8_t>(raw);if(length==2)data[1]=static_cast<uint8_t>(raw>>8);
            if(d.short_gain_read)return length-1;
            d.snapshot_fields|=snapshot;
            if(transfer->bRequest==0x81) {
                if(selector==2 && d.volume_writes>0 && value==d.expected_gain)d.volume_verified=true;
                if(selector==1 && d.mute_writes>0 && value==0)d.mute_verified=true;
            }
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
        if(d.fail_submission_after>=0 && d.submissions>=static_cast<uint64_t>(d.fail_submission_after)) {
            errno=ENOSPC;return-1;
        }
        auto* urb=static_cast<usbdevfs_urb*>(argument);
        if((urb->endpoint&0x80)==0)inspect_output(d,*urb);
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
            packet.status=0;
            packet.actual_length=packet.length;
            if(urb->endpoint&0x80) {
                auto* data=static_cast<uint8_t*>(urb->buffer)+offset;
                // Includes fractional packet sizes, as in the supplied earlier
                // DragonFly feedback (48.049987793 samples per USB frame).
                const uint32_t feedback=d.no_feedback?0:((48u<<14)+819u);
                for(int byte=0;byte<3;++byte) data[byte]=static_cast<uint8_t>(feedback>>(8*byte));
            } else if(d.short_output) {
                packet.actual_length=0;
            }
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
            if(d.claimed) d.reconnect_before_release=true;
            d.kernel_bound=true;++d.connects;return 0;
        }
    }
    errno=EINVAL;return-1;
}
extern "C" int __wrap_poll(pollfd* fds,nfds_t count,int timeout) {
    {
        std::lock_guard<std::mutex> guard(mutex);
        if(count!=1 || descriptors.find(fds[0].fd)==descriptors.end())
            return __real_poll(fds,count,timeout);
    }
    std::this_thread::sleep_for(std::chrono::milliseconds(std::min(timeout,2)));
    fds[0].revents=POLLOUT;return 1;
}
extern "C" int __wrap_setpriority(__priority_which_t,id_t,int) { return 0; }

int main() {
    try {
        check(du_gain_api_version()==1,"Native gain ABI is explicitly versioned");
        {
            auto [fd,d]=make_device();
            std::array<char,65536> json{};
            check(du_probe(fd,json.data(),json.size())==0,"Probe succeeds");
            check(std::strstr(json.data(),"\"bits\":24")!=nullptr,"Probe PCM metadata");
            check(d->claimed==0 && d->submissions==0 && d->control_reads==0 && d->control_writes==0,
                  "Descriptor probe never claims, accesses hardware controls or streams");
            ::close(fd);
        }
        {
            auto [fd,d]=make_device();
            void* handle=start(fd);
            const auto running=status(handle);
            write_snapshot("inherited-running.json",running);
            check(running.find("\"original_db\":-12")!=std::string::npos &&
                  running.find("\"original_mute\":true")!=std::string::npos,
                  "Inherited mode reports attenuated volume and mute after claiming the device");
            wait_terminal(handle);
            const auto text=finish(handle);
            check(text.find("\"state\":\"completed\"")!=std::string::npos,"Finite USB playback completes");
            check(text.find("\"feedback_updates\":0")==std::string::npos,"Valid feedback received");
            check(d->cancellations>0 && d->reaps==d->submissions,"Every submitted URB reaped after drain/cancel");
            check(!d->closed_with_pending && d->claimed==0 && d->connects==1,"Final ownership/claim cleanup");
            check(!d->reconnect_before_release,"Reattach follows release of both audio interfaces");
            check(d->control_reads>=5 && d->control_writes==0 && d->volume==-12*256 && d->mute==1,
                  "Legacy start snapshots inherited hardware state without changing it");
            check(d->nonzero_samples>0 && d->peak_sample>=8380 && d->fractional_packets>0,
                  "USBFS receives nonzero bounded tone PCM with feedback-adjusted packet sizes");
        }
        {
            auto [a,da]=make_device(0x85);
            auto [b,db]=make_device(0x85);
            void* first=start(a,500,3000);
            void* second=start(b,1000,3000);
            std::this_thread::sleep_for(std::chrono::milliseconds(40));
            const auto sa=finish(first);
            const auto sb=finish(second);
            check(sa.find("\"state\":\"completed\"")!=std::string::npos && sb.find("\"state\":\"completed\"")!=std::string::npos,"Two same-model devices have independent sessions");
            check(da->submissions>0 && db->submissions>0 && !da->closed_with_pending && !db->closed_with_pending,"Both same-model sessions stream and cancel cleanly");
            check(da->nonzero_samples>0 && db->nonzero_samples>0,
                  "Both independent USB submissions contain nonzero PCM");
        }
        {
            auto [fd,d]=make_device();d->volume=-32768;
            void* handle=start(fd);
            const auto running=status(handle);
            write_snapshot("inherited-sentinel.json",running);
            check(running.find("\"original_raw\":32768")!=std::string::npos &&
                  running.find("\"original_silent\":true")!=std::string::npos &&
                  running.find("\"original_db\":null")!=std::string::npos,
                  "Inherited USB 0x8000 volume is reported as silence, not finite -128 dB");
            finish(handle);
            check(d->control_writes==0 && d->volume==-32768 && d->mute==1,
                  "Inherited silence sentinel remains unchanged");
        }
        for(int mode=0;mode<2;++mode) {
            auto [fd,d]=make_device();d->gain_reads_unavailable=mode==0;d->short_gain_read=mode==1;
            void* handle=start(fd);
            const auto running=status(handle);
            check(running.find("\"read_error\":\"\"")==std::string::npos,
                  "Unavailable or short inherited reads are reported as unknown");
            finish(handle);
            check(d->submissions>0 && d->control_writes==0 && !d->unexpected_control,
                  "Inherited streaming continues without attempting control writes");
        }
        {
            auto [fd,d]=make_device();d->config=fixtures::configuration_without_feature();
            void* handle=start(fd);
            const auto running=status(handle);
            check(running.find("\"feature_unit_id\":0")!=std::string::npos &&
                  running.find("\"read_error\":\"\"")==std::string::npos,
                  "Missing Feature Unit is explicit in inherited diagnostics");
            finish(handle);
            check(d->control_reads==0 && d->control_writes==0 && d->submissions>0,
                  "Inherited mode retains streaming when gain topology is unavailable");
        }
        {
            auto [fd,d]=make_device();d->config=fixtures::configuration_without_feature();
            expect_gain_failure(fd,d,"Missing Feature Unit");
            check(d->control_writes==0,"Unknown topology cannot cause any hardware write");
        }
        {
            auto [fd,d]=make_device(0x85);
            d->descriptor=fixtures::cobalt_photo_device();d->config=fixtures::cobalt_photo_configuration();
            d->feature_unit=5;
            void* handle=start(fd,1000,1000,true);
            const auto running=status(handle);
            write_snapshot("controlled-running.json",running);
            check(running.find("\"feature_unit_id\":5")!=std::string::npos &&
                  running.find("\"verified\":true")!=std::string::npos,
                  "Actual master-only Cobalt descriptor has verified controlled gain");
            {std::lock_guard<std::mutex> guard(mutex);
                check(d->volume==0 && d->mute==0 && d->written_selectors.size()>=2 &&
                      d->written_selectors[0]==2 && d->written_selectors[1]==1,
                      "Advertised volume is established before unmuting the DAC");}
            wait_terminal(handle);
            const auto text=finish(handle);
            write_snapshot("controlled-final.json",text);
            verify_gain_cleanup(*d,text);
            check(d->nonzero_samples>0,"Controlled Cobalt session submits nonzero PCM");
        }
        {
            auto [fd,d]=make_device();
            d->config[fixtures::find(d->config,0x24,6)+6]=2;d->advertised_controls=2;d->mute=0;
            void* handle=start(fd,500,1000,true);
            const auto text=finish(handle);
            verify_gain_cleanup(*d,text);
            check(d->mute_writes==0,"Do not invent a mute control when only volume is advertised");
        }
        {
            auto [fd,d]=make_device();d->volume=-32768;
            void* handle=start(fd,500,1000,true);
            const auto text=finish(handle);
            verify_gain_cleanup(*d,text);
            check(d->volume==-32768,"Controlled manual stop restores the exact inherited silence sentinel");
        }
        {
            auto [fd,d]=make_device();d->volume_resolution=128;
            void* handle=start(fd,500,1000,true,-0.5);
            const auto running=status(handle);
            check(running.find("\"resolution_raw\":128")!=std::string::npos &&
                  running.find("\"resolution_db\":0.5")!=std::string::npos &&
                  running.find("\"applied_db\":-0.5")!=std::string::npos,
                  "A supported finite target and half-dB hardware resolution are represented exactly");
            verify_gain_cleanup(*d,finish(handle));
        }
        for(int mode=0;mode<5;++mode) {
            auto [fd,d]=make_device();
            if(mode==0)d->volume_max=-6*256;
            if(mode==1)d->volume_resolution=0;
            if(mode==2)d->volume_min=256;
            if(mode==3)d->volume_resolution=-256;
            expect_gain_failure(fd,d,"Unsupported volume range/resolution/target",mode==4?0.5:0.0);
            check(d->control_writes==0,"Invalid target or bounds fail before changing any control");
        }
        for(int mode=0;mode<2;++mode) {
            auto [fd,d]=make_device();d->gain_reads_unavailable=mode==0;d->short_gain_read=mode==1;
            expect_gain_failure(fd,d,"Required snapshot unavailable");
            check(d->control_writes==0,"All inherited values must be known before controlled writes");
        }
        for(int mode=0;mode<4;++mode) {
            auto [fd,d]=make_device();
            if(mode==0)d->gain_readback_failure=true;
            if(mode==1)d->short_gain_write_once=true;
            if(mode==2)d->bandwidth_failure=true;
            if(mode==3)d->unmute_changes_volume_once=true;
            const auto text=expect_gain_failure(fd,d,"Setup failure rollback");
            if(mode==0)check(text.find("readback")!=std::string::npos,
                             "Gain readback failure remains in startup error");
            if(mode==1)check(d->volume_writes>=2,
                             "A possibly applied short SET_CUR is rolled back");
            if(mode==3)check(text.find("readback")!=std::string::npos,
                             "Final verification catches a control changed by the later unmute write");
        }
        {
            auto [fd,d]=make_device();d->gain_readback_failure=true;d->gain_restore_failure=true;
            const auto text=expect_gain_failure(fd,d,"Failed setup and failed restoration",0.0,false);
            check(text.find("readback")!=std::string::npos &&
                  (text.find("restor")!=std::string::npos || text.find("Restor")!=std::string::npos),
                  "Startup error retains primary failure and restoration warning");
        }
        for(int mode=0;mode<3;++mode) {
            auto [fd,d]=make_device();
            if(mode==0)d->short_output=true;
            if(mode==1)d->no_feedback=true;
            if(mode==2)d->fail_submission_after=5;
            void* handle=start(fd,500,1000,true);wait_terminal(handle);
            const auto text=finish(handle);
            check(text.find("\"state\":\"error\"")!=std::string::npos,
                  "Controlled playback failure remains visible");
            verify_gain_cleanup(*d,text);
        }
        for(int mode=0;mode<3;++mode) {
            auto [fd,d]=make_device();
            d->gain_restore_failure=mode==0;d->gain_restore_readback_failure=mode==1;
            d->restoring_volume_changes_mute=mode==2;
            void* handle=start(fd,500,1000,true);
            const auto text=finish(handle);
            verify_gain_cleanup(*d,text,false);
            check(text.find("\"cleanup_warning\":\"\"")==std::string::npos,
                  "Failed or unconfirmed restoration is retained in final diagnostics");
        }
        {
            auto [fd,d]=make_device();void* handle=start(fd,500,3000,true);
            std::this_thread::sleep_for(std::chrono::milliseconds(20));
            {std::lock_guard<std::mutex> guard(mutex);d->unplugged=true;cancel(*d);}
            wait_terminal(handle);const auto text=finish(handle);
            verify_gain_cleanup(*d,text,false);
            check(text.find("\"cleanup_warning\":\"\"")==std::string::npos,
                  "Unplug records that inherited gain could not be restored");
        }
        {
            auto [fd,d]=make_device();d->bandwidth_failure=true;
            std::array<char,16384> error{};void* handle=nullptr;
            check(du_start(fd,48000,500,-60,1,1000,&handle,error.data(),error.size())<0 && handle==nullptr,"ENOSPC startup fails without live handle");
            check(std::strstr(error.data(),"periodic bandwidth")!=nullptr,"ENOSPC explains USB bandwidth");
            check(d->submissions==0 && d->claimed==0,"Failed setup submitted no URBs and released claims");
            ::close(fd);
        }
        {
            auto [fd,d]=make_device();d->short_output=true;
            void* handle=start(fd);wait_terminal(handle);
            const auto text=finish(handle);
            check(text.find("Short audio OUT packet")!=std::string::npos,"Short USB OUT packets fail visibly");
            check(!d->closed_with_pending,"Short-packet failure reaps all requests");
        }
        {
            auto [fd,d]=make_device();d->no_feedback=true;
            void* handle=start(fd);wait_terminal(handle);
            const auto text=finish(handle);
            check(text.find("without any valid UAC1")!=std::string::npos,"No valid feedback cannot report success");
            check(!d->closed_with_pending,"Feedback failure cancels cleanly");
        }
        {
            auto [fd,d]=make_device();
            void* handle=start(fd,500,3000);
            std::this_thread::sleep_for(std::chrono::milliseconds(20));
            {std::lock_guard<std::mutex> guard(mutex);d->unplugged=true;cancel(*d);}
            wait_terminal(handle);
            const auto text=finish(handle);
            check(text.find("\"state\":\"error\"")!=std::string::npos,"Unplug is surfaced as an error");
            check(!d->closed_with_pending,"Unplug completion records drained before fd close");
        }
        check(descriptors.empty(),"All original and duplicate descriptors closed");
        std::cout << "PASS: " << checks << " USBFS mocked descriptor, dual-device, feedback, stop, error and ownership checks.\n";
        return 0;
    } catch(const std::exception& e) {
        std::cerr << "FAIL: " << e.what() << '\n';return 1;
    }
}

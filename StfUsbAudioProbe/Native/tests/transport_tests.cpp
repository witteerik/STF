#include "dualusb.h"
#include "fixtures.h"

#include <linux/usbdevice_fs.h>
#include <sys/ioctl.h>
#include <sys/resource.h>
#include <fcntl.h>
#include <poll.h>
#include <unistd.h>

#include <array>
#include <atomic>
#include <chrono>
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
    Clock::time_point next_out{}, next_in{};
    int claimed = 0;
    bool kernel_bound = true;
    bool bandwidth_failure = false;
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
void* start(int fd, int frequency = 500, int duration = 1000) {
    std::array<char,16384> error{};
    void* handle=nullptr;
    const int result=du_start(fd,48000,frequency,-60,1,duration,&handle,error.data(),error.size());
    check(result==0 && handle!=nullptr,std::string("Start: ")+error.data());
    // The managed app transfers final-file-reference ownership identically.
    ::close(fd);
    return handle;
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
            packet.status=0;
            packet.actual_length=packet.length;
            if(urb->endpoint&0x80) {
                auto* data=static_cast<uint8_t*>(urb->buffer)+offset;
                const uint32_t feedback=d.no_feedback?0:(48u<<14);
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
        {
            auto [fd,d]=make_device();
            std::array<char,65536> json{};
            check(du_probe(fd,json.data(),json.size())==0,"Probe succeeds");
            check(std::strstr(json.data(),"\"bits\":24")!=nullptr,"Probe PCM metadata");
            check(d->claimed==0 && d->submissions==0,"Probe never claims or streams");
            ::close(fd);
        }
        {
            auto [fd,d]=make_device();
            void* handle=start(fd);
            wait_terminal(handle);
            const auto text=finish(handle);
            check(text.find("\"state\":\"completed\"")!=std::string::npos,"Finite USB playback completes");
            check(text.find("\"feedback_updates\":0")==std::string::npos,"Valid feedback received");
            check(d->cancellations>0 && d->reaps==d->submissions,"Every submitted URB reaped after drain/cancel");
            check(!d->closed_with_pending && d->claimed==0 && d->connects==1,"Final ownership/claim cleanup");
            check(!d->reconnect_before_release,"Reattach follows release of both audio interfaces");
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

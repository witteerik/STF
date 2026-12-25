// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.
#pragma once

#include <stdint.h>

#define STFUSB_EXPORT __attribute__((visibility("default")))
#define STFUSB_ABI_VERSION 1

#ifdef __cplusplus
extern "C" {
#endif

enum StfUsbState {
    STFUSB_PAUSED = 0,
    STFUSB_PLAYING = 1,
    STFUSB_DRAINING = 2,
    STFUSB_ERROR = 3,
    STFUSB_STOPPED = 4
};

// Fixed-width C ABI; size is 112 bytes. Counts refer to application PCM frames,
// not the silent USB packets used while paused. They are reset by pause_flush.
// A frame contains two float samples. No gain, routing, fades, dithering or SRC
// is applied to those samples. A group of DACs does not share a sample clock.
struct StfUsbStats {
    int32_t abi_version;
    int32_t struct_bytes;
    int32_t state;
    int32_t rate;
    int32_t capacity_frames;
    int32_t queued_frames;
    int32_t minimum_prime_frames;
    int32_t reserved;
    uint64_t accepted_frames;
    uint64_t submitted_frames;
    uint64_t completed_frames;
    uint64_t underruns;
    uint64_t packet_errors;
    uint64_t feedback_updates;
    uint64_t feedback_rejected;
    uint64_t generation;
    uint64_t sampled_at_ns;
    double feedback_hz;
};

// Permission/openDevice are handled by Android managed code. Probe is read-only;
// optional topology metadata comes from USBDEVFS_CONNINFO_EX on the authorized fd.
STFUSB_EXPORT int stfusb_probe(int fd, int rate, char* json, int capacity);

// Opens in PAUSED state, continuously sending USB silence and reading feedback.
// Hardware mute/volume are saved, deterministic requested dB set and read back.
// On success native owns dup(fd); caller MUST immediately close/dispose the
// original UsbDeviceConnection, before any possible close of the native handle.
// On failure handle=null and no URBs have been submitted. No device reset,
// SET_CONFIGURATION, HID claim, root operation, or Android audio API is used.
STFUSB_EXPORT int stfusb_open(int fd, int rate, int capacity_frames,
    double hardware_volume_db, void** handle, char* error, int capacity);

// One writer per handle. Nonblocking, all-or-nothing. Returns frames on success,
// 0 when there is insufficient FIFO room, -1 on invalid PCM/state/driver error.
// All samples must be finite in [-1,1]. Input is copied before return.
// Write while PAUSED to prime all DACs before sequential play calls.
STFUSB_EXPORT int stfusb_write(void* handle, const float* stereo, int frames);

// Requires at least minimum_prime_frames queued (20 ms). Does not align multiple
// DAC clocks. Returns 0/-1. Runtime errors are recorded in status and stats.
STFUSB_EXPORT int stfusb_play(void* handle);

// Stops accepting PCM and drains every previously accepted source frame. Once
// drained, becomes PAUSED and continues USB silence. 0=drained, 1=timeout (still
// draining), -1=error. timeout_ms=0 starts/polls without blocking. Call repeatedly
// or use stats; no new write until PAUSED. No native fade is added.
STFUSB_EXPORT int stfusb_drain(void* handle, int timeout_ms);

// Cancel/reap queued audio OUT URBs and discard software FIFO; retain the device,
// feedback stream and hardware gain. Re-prime and play again afterwards. Counter
// generation increments and application frame counts reset. Returns 0/-1.
// Caller serializes this with write/play/drain; abort may run concurrently.
STFUSB_EXPORT int stfusb_pause_flush(void* handle, int timeout_ms);

// Non-destructive immediate cancellation. Safe concurrently with write/stats;
// no buffer fading or draining. Call on ALL group handles before joining writer.
STFUSB_EXPORT void stfusb_abort(void* handle);

STFUSB_EXPORT int stfusb_get_stats(void* handle, struct StfUsbStats* stats, int size);
STFUSB_EXPORT int stfusb_status(void* handle, char* json, int capacity);

// Aborts/joins, releases interfaces, restores saved hardware controls best effort,
// returns final status JSON, then frees handle on EVERY return value. No other
// calls may be in flight when close is invoked. 0=report success, -1=error,
// -2=JSON buffer too small. JSON buffers are UTF-8/NUL-terminated (16 KiB advised).
STFUSB_EXPORT int stfusb_close(void* handle, char* json, int capacity);
STFUSB_EXPORT const char* stfusb_version(void);

#ifdef __cplusplus
}
#endif

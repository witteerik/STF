#pragma once

#if defined(_WIN32)
#define DU_EXPORT __declspec(dllexport)
#else
#define DU_EXPORT __attribute__((visibility("default")))
#endif

#ifdef __cplusplus
extern "C" {
#endif

// USB permission and openDevice() are performed by the managed Android app.
// Probe is read-only and neither claims interfaces nor changes configuration.
DU_EXPORT int du_probe(int fd, char* json, int capacity);

// On success the native context owns a duplicate of fd. The caller MUST close
// its UsbDeviceConnection immediately after success and before du_stop(). This
// leaves native code owning the last file reference, important for USBFS URB
// cancellation. No URBs are submitted on a failed start. After successful thread
// creation, runtime errors are reported by du_status(), never by freeing handle.
DU_EXPORT int du_start(int fd, int rate, int frequency, double dbfs,
                       int channel_mask, int duration_ms, void** handle,
                       char* error, int capacity);

// Gain API 1. Mode 0 preserves inherited hardware gain and only reads a setup
// snapshot. Mode 1 temporarily sets the requested <=0 dB gain and unmutes only
// advertised controls, verifying readback before streaming and restoring exact
// original raw controls on orderly teardown. Forced process death cannot run
// this restoration. du_start above is retained and forwards to mode 0.
DU_EXPORT int du_start_with_gain(int fd, int rate, int frequency, double digital_dbfs,
                                 int channel_mask, int duration_ms, int control_hardware_gain,
                                 double hardware_db, void** handle, char* error, int capacity);
DU_EXPORT int du_gain_api_version(void);

// Use one managed lifecycle lock: never call du_stop concurrently with status.
// JSON is NUL-terminated UTF-8. 0=success, -1=error, -2=buffer too small.
DU_EXPORT int du_status(void* handle, char* json, int capacity);

// Preferred orderly stop: stop/join/cleanup, return final status JSON, then free
// handle. The handle is invalid on ALL return values, including buffer-too-small.
DU_EXPORT int du_finish(void* handle, char* json, int capacity);

// Signals fade/drain, joins the worker, then frees its retained URB memory.
// Call on a background managed task. The normal stop drains about 100 ms.
// Null is accepted. A non-null handle becomes invalid after this call.
DU_EXPORT void du_stop(void* handle);

DU_EXPORT const char* du_version(void);

#ifdef __cplusplus
}
#endif

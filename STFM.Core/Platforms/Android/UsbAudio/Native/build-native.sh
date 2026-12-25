#!/usr/bin/env bash
set -euo pipefail

stfusb_source_dir="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
# An explicit argument is authoritative. Never fall back to another compiler
# when a supplied NDK path is invalid.
stfusb_ndk_root="${1:-${ANDROID_NDK_ROOT:-${ANDROID_NDK_HOME:-}}}"
if [[ -z "$stfusb_ndk_root" ]]; then
    printf '%s\n' 'Pass an Android NDK directory or set ANDROID_NDK_ROOT (API 36; r29 or newer).' >&2
    exit 1
fi
case "$(uname -s)" in
    Linux) stfusb_host=linux-x86_64 ;;
    Darwin) stfusb_host=darwin-x86_64 ;;
    *) printf '%s\n' 'Use build-native.ps1 on Windows.' >&2; exit 1 ;;
esac
stfusb_tool_bin="$stfusb_ndk_root/toolchains/llvm/prebuilt/$stfusb_host/bin"
if [[ ! -x "$stfusb_tool_bin/clang++" || ! -x "$stfusb_tool_bin/llvm-strip" ]]; then
    printf 'The selected NDK is invalid for this host: %s\n' "$stfusb_ndk_root" >&2
    exit 1
fi
stfusb_output="$stfusb_source_dir/out/arm64-v8a"
stfusb_publish="$stfusb_source_dir/../native-libs/arm64-v8a"
mkdir -p "$stfusb_output" "$stfusb_publish"
stfusb_temporary="$stfusb_output/libstfusb.so.tmp"
trap 'rm -f -- "$stfusb_temporary"' EXIT
"$stfusb_tool_bin/clang++" --target=aarch64-linux-android36 \
    -std=c++17 -O2 -fPIC -shared -static-libstdc++ -fvisibility=hidden \
    -Wall -Wextra -Wpedantic -Werror \
    -Wl,-z,max-page-size=16384 -Wl,-z,common-page-size=16384 \
    -Wl,-soname,libstfusb.so \
    "$stfusb_source_dir/stfusb.cpp" "$stfusb_source_dir/uac1.cpp" \
    -o "$stfusb_temporary"
"$stfusb_tool_bin/llvm-strip" --strip-unneeded "$stfusb_temporary"
mv -f -- "$stfusb_temporary" "$stfusb_output/libstfusb.so"
cp -- "$stfusb_output/libstfusb.so" "$stfusb_publish/libstfusb.so.tmp"
mv -f -- "$stfusb_publish/libstfusb.so.tmp" "$stfusb_publish/libstfusb.so"
printf 'Published %s\n' "$stfusb_publish/libstfusb.so"

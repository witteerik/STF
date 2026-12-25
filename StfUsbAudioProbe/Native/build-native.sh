#!/usr/bin/env bash
set -euo pipefail

probe_source_dir="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
probe_ndk_root="${1:-${ANDROID_NDK_ROOT:-${ANDROID_NDK_HOME:-}}}"
if [[ -z "$probe_ndk_root" ]]; then
    printf '%s\n' 'Pass an Android NDK directory or set ANDROID_NDK_ROOT (API 36; r29 or newer).' >&2
    exit 1
fi
case "$(uname -s)" in
    Linux) probe_host=linux-x86_64 ;;
    Darwin) probe_host=darwin-x86_64 ;;
    *) printf '%s\n' 'Use build-native.ps1 on Windows.' >&2; exit 1 ;;
esac
probe_tool_bin="$probe_ndk_root/toolchains/llvm/prebuilt/$probe_host/bin"
probe_output="$probe_source_dir/out/arm64-v8a"
probe_publish="$probe_source_dir/../Platforms/Android/native-libs/arm64-v8a"
mkdir -p "$probe_output" "$probe_publish"
"$probe_tool_bin/clang++" --target=aarch64-linux-android36 \
    -std=c++17 -O2 -fPIC -shared -static-libstdc++ -fvisibility=hidden \
    -Wall -Wextra -Werror \
    -Wl,-z,max-page-size=16384 -Wl,-z,common-page-size=16384 \
    -Wl,-soname,libdualusb.so \
    "$probe_source_dir/dualusb.cpp" "$probe_source_dir/uac1.cpp" \
    -llog -o "$probe_output/libdualusb.so"
"$probe_tool_bin/llvm-strip" --strip-unneeded "$probe_output/libdualusb.so"
cp "$probe_output/libdualusb.so" "$probe_publish/libdualusb.so"
printf 'Published %s\n' "$probe_publish/libdualusb.so"

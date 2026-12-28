#!/usr/bin/env bash
set -euo pipefail

probe_source_dir="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
if (( $# > 1 )); then
    printf '%s\n' 'Usage: build-native.sh [Android-NDK-directory]' >&2
    exit 1
fi
# An explicitly supplied path (including an empty one) is authoritative.
if (( $# == 1 )); then
    probe_ndk_root="$1"
else
    probe_ndk_root="${ANDROID_NDK_ROOT:-${ANDROID_NDK_HOME:-}}"
fi
if [[ -z "$probe_ndk_root" ]]; then
    printf '%s\n' 'Pass an Android NDK directory or set ANDROID_NDK_ROOT. NDK r30 is recommended; the native API baseline is 31.' >&2
    exit 1
fi
case "$(uname -s)" in
    Linux) probe_host=linux-x86_64 ;;
    Darwin) probe_host=darwin-x86_64 ;;
    *) printf '%s\n' 'Use build-native.ps1 on Windows.' >&2; exit 1 ;;
esac
probe_tool_bin="$probe_ndk_root/toolchains/llvm/prebuilt/$probe_host/bin"
if [[ ! -x "$probe_tool_bin/clang++" || ! -x "$probe_tool_bin/llvm-strip" ]]; then
    printf 'Android NDK tools not found in %s. No other NDK was selected.\n' "$probe_tool_bin" >&2
    exit 1
fi

probe_abis=(arm64-v8a armeabi-v7a)
probe_targets=(aarch64-linux-android31 armv7a-linux-androideabi31)
probe_temporary_output=''
trap 'if [[ -n "$probe_temporary_output" ]]; then rm -f -- "$probe_temporary_output"; fi' EXIT
for probe_index in "${!probe_abis[@]}"; do
    probe_abi="${probe_abis[$probe_index]}"
    probe_output="$probe_source_dir/out/android-31/$probe_abi"
    mkdir -p "$probe_output"
    probe_temporary_output="$probe_output/libdualusb.building.so"
    printf 'Building %s, Android API 31, with %s\n' "$probe_abi" "$probe_ndk_root"
    "$probe_tool_bin/clang++" "--target=${probe_targets[$probe_index]}" \
        -std=c++17 -O2 -fPIC -shared -static-libstdc++ -fvisibility=hidden \
        -Wall -Wextra -Wpedantic -Werror \
        -Wl,--no-undefined -Wl,-z,max-page-size=16384 -Wl,-z,common-page-size=16384 \
        -Wl,-soname,libdualusb.so \
        "$probe_source_dir/dualusb.cpp" "$probe_source_dir/uac1.cpp" \
        -llog -o "$probe_temporary_output"
    "$probe_tool_bin/llvm-strip" --strip-unneeded "$probe_temporary_output"
    mv -f -- "$probe_temporary_output" "$probe_output/libdualusb.so"
    probe_temporary_output=''
done

# Publish only after both ABIs have built successfully. Leave the historical
# API 36 binary in native-libs/arm64-v8a untouched.
for probe_abi in "${probe_abis[@]}"; do
    probe_output="$probe_source_dir/out/android-31/$probe_abi"
    probe_publish="$probe_source_dir/../Platforms/Android/native-libs/android-31/$probe_abi"
    mkdir -p "$probe_publish"
    cp "$probe_output/libdualusb.so" "$probe_publish/libdualusb.so"
    printf 'Published %s\n' "$probe_publish/libdualusb.so"
done

cmake_minimum_required(VERSION 3.22)
# The NDK toolchain reads ANDROID_STL while project() configures the compiler.
set(ANDROID_STL "c++_static" CACHE STRING "Android C++ runtime")
project(dualusb LANGUAGES CXX)

set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
set(CMAKE_CXX_EXTENSIONS OFF)

add_library(dualusb SHARED dualusb.cpp uac1.cpp)
target_compile_options(dualusb PRIVATE -Wall -Wextra -Wpedantic -Werror -fvisibility=hidden)
if(ANDROID)
    if(NOT ANDROID_ABI STREQUAL "arm64-v8a" AND NOT ANDROID_ABI STREQUAL "armeabi-v7a")
        message(FATAL_ERROR "This diagnostic supports Android arm64-v8a and armeabi-v7a.")
    endif()
    # The NDK's default toolchain uses ANDROID_PLATFORM_LEVEL and reserves
    # CMAKE_SYSTEM_VERSION=1. The newer toolchain uses the system version.
    if(DEFINED ANDROID_PLATFORM_LEVEL)
        set(probe_android_api "${ANDROID_PLATFORM_LEVEL}")
    else()
        set(probe_android_api "${CMAKE_SYSTEM_VERSION}")
    endif()
    if(NOT probe_android_api STREQUAL "31")
        message(FATAL_ERROR "Use -DANDROID_PLATFORM=android-31 for the Android 12 native baseline.")
    endif()
    if(NOT ANDROID_STL STREQUAL "c++_static")
        message(FATAL_ERROR "Use -DANDROID_STL=c++_static; the application does not package libc++_shared.so.")
    endif()
    target_link_options(dualusb PRIVATE "-Wl,--no-undefined"
        "-Wl,-z,max-page-size=16384" "-Wl,-z,common-page-size=16384")
    target_link_libraries(dualusb PRIVATE log)
else()
    find_package(Threads REQUIRED)
    target_link_libraries(dualusb PRIVATE Threads::Threads)
endif()

include(CTest)
if(BUILD_TESTING AND NOT ANDROID)
    add_executable(uac1_tests tests/uac1_tests.cpp uac1.cpp)
    target_include_directories(uac1_tests PRIVATE "${CMAKE_CURRENT_SOURCE_DIR}")
    target_compile_options(uac1_tests PRIVATE -Wall -Wextra -Wpedantic -Werror)
    add_test(NAME uac1_descriptors_feedback_pcm COMMAND uac1_tests)

    if(CMAKE_SYSTEM_NAME STREQUAL "Linux")
        add_executable(transport_tests tests/transport_tests.cpp dualusb.cpp uac1.cpp)
        target_include_directories(transport_tests PRIVATE "${CMAKE_CURRENT_SOURCE_DIR}")
        target_compile_options(transport_tests PRIVATE -Wall -Wextra -Wpedantic -Werror)
        target_link_libraries(transport_tests PRIVATE Threads::Threads)
        target_link_options(transport_tests PRIVATE
            "-Wl,--wrap=ioctl" "-Wl,--wrap=fcntl" "-Wl,--wrap=close"
            "-Wl,--wrap=poll" "-Wl,--wrap=setpriority")
        add_test(NAME usbfs_mocked_lifecycle COMMAND transport_tests)
    endif()
endif()

#pragma once
#include <cstdint>
#include <vector>

namespace fixtures {
inline std::vector<uint8_t> device(int pid = 0x83) {
    return {18,1,0x10,0x01,0,0,0,64,0xb4,0x21,
            static_cast<uint8_t>(pid),0,0x08,0x01,1,2,3,1};
}
inline std::vector<uint8_t> configuration() {
    // Synthetic descriptors matching the supplied DragonFly endpoint layout.
    // This is a parser fixture, not a capture of either physical DAC's complete
    // descriptors. AC topology units not used by this driver are omitted.
    std::vector<uint8_t> bytes{
        9,2,0,0,3,1,0,0x80,40,
        9,4,0,0,0,1,1,0,0,
        9,0x24,1,0,1,9,0,1,1,
        9,4,1,0,0,1,2,0,0,
        9,4,1,1,2,1,2,0,0,
        7,0x24,1,1,1,1,0,
        20,0x24,2,1,2,3,24,4,
            0x44,0xac,0, 0x80,0xbb,0, 0x88,0x58,1, 0x00,0x77,1,
        9,5,1,5,0x4c,2,1,0,0x81,
        7,0x25,1,1,0,0,0,
        9,5,0x81,5,3,0,1,0,0,
        9,4,2,0,1,3,0,0,0,
        7,5,0x82,3,64,0,32
    };
    bytes[2] = static_cast<uint8_t>(bytes.size());
    bytes[3] = static_cast<uint8_t>(bytes.size() >> 8);
    return bytes;
}
inline size_t find(const std::vector<uint8_t>& bytes, int type, int subtype_or_address = -1) {
    for (size_t p = 0; p + 1 < bytes.size(); p += bytes[p])
        if (bytes[p + 1] == type && (subtype_or_address < 0 || bytes[p + 2] == subtype_or_address)) return p;
    return bytes.size();
}
} // namespace fixtures

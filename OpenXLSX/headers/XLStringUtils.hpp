/*
 * OpenXLSX-NX - Modern High-Performance C++ Excel Library
 *
 * Original work Copyright (c) 2018-2025, Kenneth Troldal Balslev and OpenXLSX contributors
 * Modified work Copyright (c) 2026, Curry Tang and OpenXLSX-NX contributors
 *
 * Distributed under the BSD 3-Clause License.
 * See LICENSE.md in the project root or https://opensource.org/licenses/BSD-3-Clause
 */

#ifndef OPENXLSX_XLSTRINGUTILS_HPP
#define OPENXLSX_XLSTRINGUTILS_HPP

#include <cstddef>
#include <cstdint>
#include <gsl/span>
#include <string>
#include <string_view>
#include <utility>

#include "OpenXLSX-Exports.hpp"
#include "XLConstants.hpp"

namespace OpenXLSX
{
    inline bool isCleanXmlString(std::string_view sv) noexcept
    {
        for (char c : sv) {
            unsigned char uc = static_cast<unsigned char>(c);
            if (uc < 0x20 && uc != 0x09 && uc != 0x0A && uc != 0x0D) {
                return false;
            }
        }
        return true;
    }

    inline std::string sanitizeXmlString(std::string_view sv)
    {
        std::string result;
        result.reserve(sv.size());
        for (char c : sv) {
            unsigned char uc = static_cast<unsigned char>(c);
            if (uc >= 0x20 || uc == 0x09 || uc == 0x0A || uc == 0x0D) {
                result += c;
            }
        }
        return result;
    }

    inline void appendEscaped(std::string& out, std::string_view sv)
    {
        for (char c : sv) {
            switch (c) {
                case '<':
                    out += "&lt;";
                    break;
                case '>':
                    out += "&gt;";
                    break;
                case '&':
                    out += "&amp;";
                    break;
                case '"':
                    out += "&quot;";
                    break;
                case '\'':
                    out += "&apos;";
                    break;
                default:
                    out += c;
                    break;
            }
        }
    }

    inline uint16_t extractColumnFromCellRef(const char* cellRef) noexcept
    {
        if (cellRef == nullptr or *cellRef == '\0') return 0;

        uint32_t    colNo = 0;
        const char* p     = cellRef;

        while (*p >= 'A' and *p <= 'Z') {
            colNo = colNo * 26 + static_cast<uint32_t>(*p - 'A' + 1);
            ++p;
        }

        return (colNo > 0 and colNo <= MAX_COLS) ? static_cast<uint16_t>(colNo) : 0;
    }

    inline char* columnToLetters(uint16_t colNo, char* buffer) noexcept
    {
        char temp[4];
        int  idx = 0;

        while (colNo > 0) {
            --colNo;
            temp[idx++] = static_cast<char>('A' + (colNo % 26));
            colNo /= 26;
        }

        int j = 0;
        while (idx > 0) { buffer[j++] = temp[--idx]; }
        buffer[j] = '\0';

        return buffer;
    }

#if defined(__GNUC__) || defined(__clang__)
    __attribute__((always_inline)) inline char* makeCellAddress(uint32_t row, uint16_t col, char* buffer) noexcept
#elif defined(_MSC_VER)
    __forceinline char* makeCellAddress(uint32_t row, uint16_t col, char* buffer) noexcept
#else
    inline char* makeCellAddress(uint32_t row, uint16_t col, char* buffer) noexcept
#endif
    {
        char* p = buffer;
        char  colLetters[4];
        columnToLetters(col, colLetters);

        for (const char* c = colLetters; *c; ++c) { *p++ = *c; }

        char     rowStr[12];
        int      idx = 0;
        uint32_t r   = row;
        do {
            rowStr[idx++] = static_cast<char>('0' + (r % 10));
            r /= 10;
        }
        while (r > 0);

        while (idx > 0) { *p++ = rowStr[--idx]; }
        *p = '\0';

        return buffer;
    }

    template<class T>
    void ignore(const T&)
    {}

    inline std::pair<uint32_t, uint32_t> getImageDimensions(const std::string& data)
    {
        if (data.size() < 8) return {0, 0};

        if (reinterpret_cast<const uint8_t*>(data.data())[0] == 0x89 and data.substr(1, 3) == "PNG") {
            if (data.size() < 24) return {0, 0};
            const uint8_t* p = reinterpret_cast<const uint8_t*>(data.data());
            uint32_t w = (static_cast<uint32_t>(p[16]) << 24) | (static_cast<uint32_t>(p[17]) << 16) | (static_cast<uint32_t>(p[18]) << 8) |
                         static_cast<uint32_t>(p[19]);
            uint32_t h = (static_cast<uint32_t>(p[20]) << 24) | (static_cast<uint32_t>(p[21]) << 16) | (static_cast<uint32_t>(p[22]) << 8) |
                         static_cast<uint32_t>(p[23]);
            return {w, h};
        }

        if (reinterpret_cast<const uint8_t*>(data.data())[0] == 0xFF and reinterpret_cast<const uint8_t*>(data.data())[1] == 0xD8) {
            size_t offset = 2;
            while (offset + 4 < data.size()) {
                const uint8_t* p = reinterpret_cast<const uint8_t*>(data.data()) + offset;
                if (p[0] != 0xFF) break;
                uint8_t  marker = p[1];
                uint32_t length = (static_cast<uint32_t>(p[2]) << 8) | static_cast<uint32_t>(p[3]);

                if ((marker >= 0xC0 and marker <= 0xC3) or (marker >= 0xC5 and marker <= 0xC7) or (marker >= 0xC9 and marker <= 0xCB) ||
                    (marker >= 0xCD and marker <= 0xCF))
                {
                    if (offset + 9 > data.size()) return {0, 0};
                    uint32_t h = (static_cast<uint32_t>(p[5]) << 8) | static_cast<uint32_t>(p[6]);
                    uint32_t w = (static_cast<uint32_t>(p[7]) << 8) | static_cast<uint32_t>(p[8]);
                    return {w, h};
                }
                offset += length + 2;
            }
        }

        return {0, 0};
    }

    [[nodiscard]] OPENXLSX_EXPORT std::string BinaryAsHexString(gsl::span<const std::byte> data);
    [[nodiscard]] OPENXLSX_EXPORT uint16_t    ExcelPasswordHash(std::string_view password);
    [[nodiscard]] OPENXLSX_EXPORT std::string ExcelPasswordHashAsString(std::string_view password);

    [[nodiscard]] std::string getPathARelativeToPathB(std::string_view pathA, std::string_view pathB);
    [[nodiscard]] std::string eliminateDotAndDotDotFromPath(std::string_view path);

}    // namespace OpenXLSX

#endif    // OPENXLSX_XLSTRINGUTILS_HPP

/*
 * OpenXLSX-NX - Modern High-Performance C++ Excel Library
 *
 * Original work Copyright (c) 2018-2025, Kenneth Troldal Balslev and OpenXLSX contributors
 * Modified work Copyright (c) 2026, Curry Tang and OpenXLSX-NX contributors
 *
 * Distributed under the BSD 3-Clause License.
 * See LICENSE.md in the project root or https://opensource.org/licenses/BSD-3-Clause
 */

#include "XLDynamicFilter.hpp"
#include <array>
#include <utility>

namespace OpenXLSX
{
    namespace
    {
        constexpr std::array<std::pair<XLDynamicFilterType, std::string_view>, 34> kDynamicFilterMap = {{
            {XLDynamicFilterType::AboveAverage, "aboveAverage"},
            {XLDynamicFilterType::BelowAverage, "belowAverage"},
            {XLDynamicFilterType::Tomorrow, "tomorrow"},
            {XLDynamicFilterType::Today, "today"},
            {XLDynamicFilterType::Yesterday, "yesterday"},
            {XLDynamicFilterType::NextWeek, "nextWeek"},
            {XLDynamicFilterType::ThisWeek, "thisWeek"},
            {XLDynamicFilterType::LastWeek, "lastWeek"},
            {XLDynamicFilterType::NextMonth, "nextMonth"},
            {XLDynamicFilterType::ThisMonth, "thisMonth"},
            {XLDynamicFilterType::LastMonth, "lastMonth"},
            {XLDynamicFilterType::NextQuarter, "nextQuarter"},
            {XLDynamicFilterType::ThisQuarter, "thisQuarter"},
            {XLDynamicFilterType::LastQuarter, "lastQuarter"},
            {XLDynamicFilterType::NextYear, "nextYear"},
            {XLDynamicFilterType::ThisYear, "thisYear"},
            {XLDynamicFilterType::LastYear, "lastYear"},
            {XLDynamicFilterType::YearToDate, "yearToDate"},
            {XLDynamicFilterType::Q1, "Q1"},
            {XLDynamicFilterType::Q2, "Q2"},
            {XLDynamicFilterType::Q3, "Q3"},
            {XLDynamicFilterType::Q4, "Q4"},
            {XLDynamicFilterType::M1, "M1"},
            {XLDynamicFilterType::M2, "M2"},
            {XLDynamicFilterType::M3, "M3"},
            {XLDynamicFilterType::M4, "M4"},
            {XLDynamicFilterType::M5, "M5"},
            {XLDynamicFilterType::M6, "M6"},
            {XLDynamicFilterType::M7, "M7"},
            {XLDynamicFilterType::M8, "M8"},
            {XLDynamicFilterType::M9, "M9"},
            {XLDynamicFilterType::M10, "M10"},
            {XLDynamicFilterType::M11, "M11"},
            {XLDynamicFilterType::M12, "M12"},
        }};
    }    // namespace

    std::string XLDynamicFilterTypeToString(XLDynamicFilterType type)
    {
        for (const auto& [k, v] : kDynamicFilterMap) {
            if (k == type) return std::string(v);
        }
        return "";
    }

    XLDynamicFilterType XLDynamicFilterTypeFromString(std::string_view str)
    {
        for (const auto& [k, v] : kDynamicFilterMap) {
            if (v == str) return k;
        }
        return XLDynamicFilterType::Null;
    }
}    // namespace OpenXLSX
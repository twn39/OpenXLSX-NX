/*
 * OpenXLSX-NX - Modern High-Performance C++ Excel Library
 *
 * Original work Copyright (c) 2018-2025, Kenneth Troldal Balslev and OpenXLSX contributors
 * Modified work Copyright (c) 2026, Curry Tang and OpenXLSX-NX contributors
 *
 * Distributed under the BSD 3-Clause License.
 * See LICENSE.md in the project root or https://opensource.org/licenses/BSD-3-Clause
 */

#include "XLWorksheet.hpp"

#include "XLCell.hpp"
#include "XLCellReference.hpp"
#include "XLComments.hpp"
#include "XLConstants.hpp"
#include "XLDocument.hpp"
#include "XLDrawing.hpp"
#include "XLException.hpp"
#include "XLFormulaEngine.hpp"
#include "XLMergeCells.hpp"
#include "XLTables.hpp"
#include "XLThreadedComments.hpp"
#include "XLWorkbook.hpp"
#include "XLWorksheetImpl.hpp"
#include "XLXmlHelpers.hpp"

#include <algorithm>
#include <cctype>
#include <charconv>
#include <cstdint>
#include <optional>
#include <pugixml.hpp>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

namespace OpenXLSX
{
    namespace
    {
        struct XLShiftSpec
        {
            int32_t  rowDelta{0};
            int32_t  colDelta{0};
            uint32_t fromRow{1};    // 1-based anchor: first inserted or first deleted row
            uint16_t fromCol{1};    // 1-based anchor: first inserted or first deleted column

            [[nodiscard]] bool isRowDeleted(uint32_t r) const noexcept
            {
                return rowDelta < 0 && r >= fromRow && r < fromRow + static_cast<uint32_t>(-rowDelta);
            }

            [[nodiscard]] bool isColDeleted(uint16_t c) const noexcept
            {
                return colDelta < 0 && c >= fromCol && static_cast<uint32_t>(c) < static_cast<uint32_t>(fromCol) + static_cast<uint32_t>(-colDelta);
            }

            [[nodiscard]] bool shiftRow(uint32_t& r) const noexcept
            {
                if (rowDelta == 0) return true;
                if (rowDelta > 0) {
                    if (r >= fromRow) {
                        r = static_cast<uint32_t>(std::min<int64_t>(OpenXLSX::MAX_ROWS, static_cast<int64_t>(r) + rowDelta));
                    }
                    return true;
                }
                const uint32_t delEnd = fromRow + static_cast<uint32_t>(-rowDelta) - 1;
                if (r < fromRow) return true;
                if (r <= delEnd) return false;
                r = static_cast<uint32_t>(static_cast<int64_t>(r) + rowDelta);
                return true;
            }

            [[nodiscard]] bool shiftCol(uint16_t& c) const noexcept
            {
                if (colDelta == 0) return true;
                if (colDelta > 0) {
                    if (c >= fromCol) {
                        c = static_cast<uint16_t>(std::min<int64_t>(OpenXLSX::MAX_COLS, static_cast<int64_t>(c) + colDelta));
                    }
                    return true;
                }
                const uint32_t delEnd = static_cast<uint32_t>(fromCol) + static_cast<uint32_t>(-colDelta) - 1;
                if (c < fromCol) return true;
                if (c <= delEnd) return false;
                c = static_cast<uint16_t>(static_cast<int64_t>(c) + colDelta);
                return true;
            }

            [[nodiscard]] bool shiftRowSpan(uint32_t& r1, uint32_t& r2) const noexcept
            {
                if (rowDelta == 0) return true;
                const bool swapped = (r1 > r2);
                uint32_t   lo      = swapped ? r2 : r1;
                uint32_t   hi      = swapped ? r1 : r2;

                if (rowDelta > 0) {
                    if (lo >= fromRow) lo = static_cast<uint32_t>(std::min<int64_t>(OpenXLSX::MAX_ROWS, static_cast<int64_t>(lo) + rowDelta));
                    if (hi >= fromRow) hi = static_cast<uint32_t>(std::min<int64_t>(OpenXLSX::MAX_ROWS, static_cast<int64_t>(hi) + rowDelta));
                }
                else {
                    const uint32_t delEnd = fromRow + static_cast<uint32_t>(-rowDelta) - 1;
                    if (lo >= fromRow && hi <= delEnd) return false;
                    if (lo > delEnd) lo = static_cast<uint32_t>(static_cast<int64_t>(lo) + rowDelta);
                    else if (lo >= fromRow) lo = fromRow;

                    if (hi > delEnd) hi = static_cast<uint32_t>(static_cast<int64_t>(hi) + rowDelta);
                    else if (hi >= fromRow) hi = fromRow - 1;
                    if (lo > hi) return false;
                }

                r1 = swapped ? hi : lo;
                r2 = swapped ? lo : hi;
                return true;
            }

            [[nodiscard]] bool shiftColSpan(uint16_t& c1, uint16_t& c2) const noexcept
            {
                if (colDelta == 0) return true;
                const bool swapped = (c1 > c2);
                uint16_t   lo      = swapped ? c2 : c1;
                uint16_t   hi      = swapped ? c1 : c2;

                if (colDelta > 0) {
                    if (lo >= fromCol) lo = static_cast<uint16_t>(std::min<int64_t>(OpenXLSX::MAX_COLS, static_cast<int64_t>(lo) + colDelta));
                    if (hi >= fromCol) hi = static_cast<uint16_t>(std::min<int64_t>(OpenXLSX::MAX_COLS, static_cast<int64_t>(hi) + colDelta));
                }
                else {
                    const uint32_t delEnd = static_cast<uint32_t>(fromCol) + static_cast<uint32_t>(-colDelta) - 1;
                    if (lo >= fromCol && hi <= delEnd) return false;
                    if (lo > delEnd) lo = static_cast<uint16_t>(static_cast<int64_t>(lo) + colDelta);
                    else if (lo >= fromCol) lo = fromCol;

                    if (hi > delEnd) hi = static_cast<uint16_t>(static_cast<int64_t>(hi) + colDelta);
                    else if (hi >= fromCol) hi = static_cast<uint16_t>(fromCol - 1);
                    if (lo > hi) return false;
                }

                c1 = swapped ? hi : lo;
                c2 = swapped ? lo : hi;
                return true;
            }
        };

        struct ParsedCoord
        {
            bool     hasCol{false};
            bool     hasRow{false};
            bool     absCol{false};
            bool     absRow{false};
            uint16_t col{0};
            uint32_t row{0};
        };

        bool asciiCaseInsensitiveEqual(std::string_view a, std::string_view b) noexcept
        {
            if (a.size() != b.size()) return false;
            for (std::size_t i = 0; i < a.size(); ++i) {
                if (std::toupper(static_cast<unsigned char>(a[i])) != std::toupper(static_cast<unsigned char>(b[i]))) return false;
            }
            return true;
        }

        std::string unquoteSheetName(std::string_view raw)
        {
            if (raw.size() >= 2 && raw.front() == '\'' && raw.back() == '\'') {
                std::string out;
                out.reserve(raw.size() - 2);
                for (std::size_t i = 1; i + 1 < raw.size(); ++i) {
                    if (raw[i] == '\'' && i + 2 < raw.size() && raw[i + 1] == '\'') {
                        out += '\'';
                        ++i;
                    }
                    else {
                        out += raw[i];
                    }
                }
                return out;
            }
            return std::string(raw);
        }

        std::size_t findUnquotedBang(std::string_view raw) noexcept
        {
            bool inQuote = false;
            for (std::size_t i = 0; i < raw.size(); ++i) {
                if (raw[i] == '\'') {
                    if (inQuote && i + 1 < raw.size() && raw[i + 1] == '\'') ++i;
                    else inQuote = !inQuote;
                }
                else if (raw[i] == '!' && !inQuote) {
                    return i;
                }
            }
            return std::string_view::npos;
        }

        std::optional<ParsedCoord> parseCoord(std::string_view s)
        {
            if (s.empty()) return std::nullopt;
            ParsedCoord pc{};
            std::size_t i = 0;

            bool leadingDollar = false;
            if (s[i] == '$') {
                leadingDollar = true;
                ++i;
            }

            std::size_t colStart = i;
            while (i < s.size() && std::isalpha(static_cast<unsigned char>(s[i]))) ++i;
            std::size_t colLen = i - colStart;

            if (colLen > 0) {
                if (colLen > 3) return std::nullopt;
                uint32_t colVal = 0;
                for (std::size_t k = colStart; k < i; ++k) {
                    colVal = colVal * 26 + static_cast<uint32_t>(std::toupper(static_cast<unsigned char>(s[k])) - 'A' + 1);
                }
                if (colVal < 1 || colVal > OpenXLSX::MAX_COLS) return std::nullopt;
                pc.hasCol = true;
                pc.absCol = leadingDollar;
                pc.col    = static_cast<uint16_t>(colVal);
                leadingDollar = false;
            }

            if (i < s.size() && s[i] == '$') {
                if (!pc.hasCol) return std::nullopt;
                pc.absRow = true;
                ++i;
            }
            else if (!pc.hasCol && leadingDollar) {
                pc.absRow = true;
            }

            std::size_t rowStart = i;
            while (i < s.size() && std::isdigit(static_cast<unsigned char>(s[i]))) ++i;
            std::size_t rowLen = i - rowStart;

            if (i != s.size()) return std::nullopt;

            if (rowLen > 0) {
                uint32_t rowVal = 0;
                auto     res    = std::from_chars(s.data() + rowStart, s.data() + rowStart + rowLen, rowVal);
                if (res.ec != std::errc{} || rowVal < 1 || rowVal > OpenXLSX::MAX_ROWS) return std::nullopt;
                pc.hasRow = true;
                pc.row    = rowVal;
            }

            if (!pc.hasCol && !pc.hasRow) return std::nullopt;
            return pc;
        }

        std::string formatCoord(const ParsedCoord& pc)
        {
            std::string out;
            if (pc.hasCol) {
                if (pc.absCol) out += '$';
                out += XLCellReference::columnAsString(pc.col);
            }
            if (pc.hasRow) {
                if (pc.absRow) out += '$';
                out += std::to_string(pc.row);
            }
            return out;
        }

        // Shift an unqualified A1 cell or A1:B2 / A:C / 1:5 range. Returns nullopt if deleted (#REF!).
        std::optional<std::string> shiftLocalRefOrRange(std::string_view localRef, const XLShiftSpec& spec)
        {
            auto colon = localRef.find(':');
            if (colon == std::string_view::npos) {
                auto pc = parseCoord(localRef);
                if (!pc || !pc->hasCol || !pc->hasRow) return std::string(localRef);
                if (!spec.shiftCol(pc->col) || !spec.shiftRow(pc->row)) return std::nullopt;
                return formatCoord(*pc);
            }

            auto p1 = parseCoord(localRef.substr(0, colon));
            auto p2 = parseCoord(localRef.substr(colon + 1));
            if (!p1 || !p2) return std::string(localRef);

            if (p1->hasCol && p2->hasCol && p1->hasRow && p2->hasRow) {
                if (!spec.shiftColSpan(p1->col, p2->col) || !spec.shiftRowSpan(p1->row, p2->row)) return std::nullopt;
                return formatCoord(*p1) + ":" + formatCoord(*p2);
            }
            if (p1->hasCol && p2->hasCol && !p1->hasRow && !p2->hasRow) {
                if (!spec.shiftColSpan(p1->col, p2->col)) return std::nullopt;
                return formatCoord(*p1) + ":" + formatCoord(*p2);
            }
            if (p1->hasRow && p2->hasRow && !p1->hasCol && !p2->hasCol) {
                if (!spec.shiftRowSpan(p1->row, p2->row)) return std::nullopt;
                return formatCoord(*p1) + ":" + formatCoord(*p2);
            }
            return std::string(localRef);
        }

        std::string shiftFormulaString(std::string_view   formula,
                                       const XLShiftSpec& spec,
                                       std::string_view   targetSheet,
                                       bool               isSameSheet)
        {
            if (formula.empty() || (spec.rowDelta == 0 && spec.colDelta == 0)) return std::string(formula);

            const auto  tokens = XLFormulaLexer::tokenize(formula);
            std::string out;
            out.reserve(formula.size() + 16);
            std::size_t cursor = 0;

            for (std::size_t idx = 0; idx < tokens.size(); ++idx) {
                const auto& tok = tokens[idx];

                // Handle unquoted whole-row ranges like 1:5 (lexed as Number, Colon, Number)
                if (isSameSheet && spec.rowDelta != 0 && tok.kind == XLTokenKind::Number && idx + 2 < tokens.size() &&
                    tokens[idx + 1].kind == XLTokenKind::Colon && tokens[idx + 2].kind == XLTokenKind::Number)
                {
                    const auto&      endTok = tokens[idx + 2];
                    std::size_t      rawEnd = endTok.offset + endTok.length;
                    std::string_view raw    = formula.substr(tok.offset, rawEnd - tok.offset);
                    auto             p1     = parseCoord(tok.text);
                    auto             p2     = parseCoord(endTok.text);
                    if (p1 && p2 && p1->hasRow && !p1->hasCol && p2->hasRow && !p2->hasCol) {
                        auto shifted = shiftLocalRefOrRange(raw, spec);
                        std::string repl = shifted ? *shifted : std::string("#REF!");
                        if (repl != raw) {
                            out.append(formula.substr(cursor, tok.offset - cursor));
                            out.append(repl);
                            cursor = rawEnd;
                        }
                        idx += 2;
                        continue;
                    }
                }

                if (tok.kind != XLTokenKind::CellRef || tok.length == 0) continue;

                std::string_view raw     = formula.substr(tok.offset, tok.length);
                std::size_t      bangPos = findUnquotedBang(raw);

                std::string_view prefixWithBang{};
                std::string_view localRef = raw;
                if (bangPos != std::string_view::npos) {
                    std::string_view sheetPrefix = raw.substr(0, bangPos);
                    if (sheetPrefix.find('[') != std::string_view::npos || sheetPrefix.find(']') != std::string_view::npos) continue;
                    if (!asciiCaseInsensitiveEqual(unquoteSheetName(sheetPrefix), targetSheet)) continue;
                    prefixWithBang = raw.substr(0, bangPos + 1);
                    localRef       = raw.substr(bangPos + 1);
                }
                else if (!isSameSheet) {
                    continue;
                }

                auto        shifted = shiftLocalRefOrRange(localRef, spec);
                std::string replacement;
                if (shifted) {
                    replacement.reserve(prefixWithBang.size() + shifted->size());
                    replacement.append(prefixWithBang);
                    replacement.append(*shifted);
                }
                else {
                    replacement.reserve(prefixWithBang.size() + 5);
                    replacement.append(prefixWithBang);
                    replacement.append("#REF!");
                }

                if (replacement != raw) {
                    out.append(formula.substr(cursor, tok.offset - cursor));
                    out.append(replacement);
                    cursor = tok.offset + tok.length;
                }
            }

            if (cursor == 0) return std::string(formula);
            out.append(formula.substr(cursor));
            return out;
        }

        std::string shiftSqref(std::string_view sqref, const XLShiftSpec& spec)
        {
            std::string result;
            std::size_t pos = 0;
            while (pos < sqref.size()) {
                while (pos < sqref.size() && sqref[pos] == ' ') ++pos;
                if (pos >= sqref.size()) break;
                std::size_t end = sqref.find(' ', pos);
                if (end == std::string_view::npos) end = sqref.size();

                std::string_view seg     = sqref.substr(pos, end - pos);
                auto             shifted = shiftLocalRefOrRange(seg, spec);
                if (shifted && !shifted->empty()) {
                    if (!result.empty()) result += ' ';
                    result += *shifted;
                }
                pos = end;
            }
            return result;
        }

        // Materialize shared formula groups whose expansion could diverge after the structural shift.
        void materializeAffectedSharedFormulas(XMLNode             sheetData,
                                               XLSharedStringsRef  sharedStrings,
                                               XLDocument&         doc,
                                               const XLShiftSpec&  spec,
                                               std::string_view    targetSheet,
                                               bool                isSameSheet)
        {
            if (sheetData.empty()) return;

            struct SharedGroup
            {
                XMLNode              masterCell{};
                std::vector<XMLNode> followers{};
            };

            std::unordered_map<uint32_t, SharedGroup> groups;
            for (XMLNode rowNode = sheetData.first_child_of_type(pugi::node_element); !rowNode.empty();
                 rowNode         = rowNode.next_sibling_of_type(pugi::node_element))
            {
                for (XMLNode cellNode = rowNode.first_child_of_type(pugi::node_element); !cellNode.empty();
                     cellNode         = cellNode.next_sibling_of_type(pugi::node_element))
                {
                    XMLNode fNode = cellNode.child("f");
                    if (fNode.empty() || std::string_view(fNode.attribute("t").value()) != "shared") continue;
                    uint32_t si = fNode.attribute("si").as_uint();
                    if (!std::string_view(fNode.text().get()).empty()) {
                        groups[si].masterCell = cellNode;
                    }
                    else {
                        groups[si].followers.push_back(cellNode);
                    }
                }
            }

            if (groups.empty()) return;

            for (auto& [si, grp] : groups) {
                if (grp.masterCell.empty()) continue;

                XMLNode          masterF   = grp.masterCell.child("f");
                std::string_view masterTxt = masterF.text().get();
                // For cross-sheet shifts, skip shared groups that do not reference another sheet at all.
                if (!isSameSheet && masterTxt.find('!') == std::string_view::npos) continue;

                bool needsMaterialize = false;
                if (isSameSheet) {
                    XLCellReference mRef(grp.masterCell.attribute("r").value());
                    if (spec.isRowDeleted(mRef.row()) || spec.isColDeleted(mRef.column()) || !grp.followers.empty()) {
                        // Materialize any group with followers on the mutated sheet so relative
                        // expansions across insert/delete boundaries can never silently diverge.
                        needsMaterialize = true;
                    }
                }
                else if (!grp.followers.empty()) {
                    // On another sheet, materialize if the master formula targets the mutated sheet.
                    std::string probe = shiftFormulaString(masterTxt, spec, targetSheet, false);
                    if (probe != masterTxt || masterTxt.find('!') != std::string_view::npos) {
                        needsMaterialize = true;
                    }
                }

                if (!needsMaterialize) continue;

                // Expand every follower before removing master's shared attributes.
                std::vector<std::pair<XMLNode, std::string>> expandedFollowers;
                expandedFollowers.reserve(grp.followers.size());
                for (XMLNode followerCell : grp.followers) {
                    std::string expanded = XLCell(followerCell, sharedStrings).formula().get();
                    expandedFollowers.emplace_back(followerCell, std::move(expanded));
                }

                for (auto& [followerCell, expanded] : expandedFollowers) {
                    XMLNode fNode = followerCell.child("f");
                    fNode.remove_attribute("t");
                    fNode.remove_attribute("ref");
                    fNode.remove_attribute("si");
                    fNode.text().set(expanded.c_str());
                }

                masterF.remove_attribute("t");
                masterF.remove_attribute("ref");
                masterF.remove_attribute("si");
            }

            doc.sharedFormulas(XLInternalAccess{}).erase(sheetData.internal_object());
        }

        void rewriteRowCellRefs(XMLNode rowNode, uint32_t newRow)
        {
            for (XMLNode cellNode = rowNode.first_child_of_type(pugi::node_element); !cellNode.empty();
                 cellNode         = cellNode.next_sibling_of_type(pugi::node_element))
            {
                std::string_view cellRef = cellNode.attribute("r").value();
                std::size_t      pos     = 0;
                while (pos < cellRef.size() && !std::isdigit(static_cast<unsigned char>(cellRef[pos])) && cellRef[pos] != '$') ++pos;
                std::string newRef;
                newRef.reserve(pos + 8);
                for (std::size_t k = 0; k < pos; ++k) {
                    if (cellRef[k] != '$') newRef += cellRef[k];
                }
                newRef += std::to_string(newRow);
                cellNode.attribute("r").set_value(newRef.c_str());
            }
        }

        // Single-pass row deletion + shift (O(N)) for delete, or reverse-pass for insert.
        void shiftSheetDataRows(XMLNode sheetData, const XLShiftSpec& spec)
        {
            if (sheetData.empty() || spec.rowDelta == 0) return;

            if (spec.rowDelta < 0) {
                const uint32_t delEnd  = spec.fromRow + static_cast<uint32_t>(-spec.rowDelta) - 1;
                XMLNode        rowNode = sheetData.first_child_of_type(pugi::node_element);
                while (!rowNode.empty()) {
                    XMLNode  next = rowNode.next_sibling_of_type(pugi::node_element);
                    uint32_t r    = static_cast<uint32_t>(rowNode.attribute("r").as_ullong());
                    if (r >= spec.fromRow && r <= delEnd) {
                        sheetData.remove_child(rowNode);
                    }
                    else if (r > delEnd) {
                        uint32_t newR = static_cast<uint32_t>(static_cast<int64_t>(r) + spec.rowDelta);
                        rowNode.attribute("r").set_value(newR);
                        rewriteRowCellRefs(rowNode, newR);
                    }
                    rowNode = next;
                }
            }
            else {
                XMLNode rowNode = sheetData.last_child_of_type(pugi::node_element);
                while (!rowNode.empty()) {
                    XMLNode  prev = rowNode.previous_sibling_of_type(pugi::node_element);
                    uint32_t r    = static_cast<uint32_t>(rowNode.attribute("r").as_ullong());
                    if (r >= spec.fromRow) {
                        uint32_t newR = static_cast<uint32_t>(std::min<int64_t>(OpenXLSX::MAX_ROWS, static_cast<int64_t>(r) + spec.rowDelta));
                        rowNode.attribute("r").set_value(newR);
                        rewriteRowCellRefs(rowNode, newR);
                    }
                    rowNode = prev;
                }
            }
        }

        void shiftColsNode(XMLNode rootNode, const XLShiftSpec& spec)
        {
            if (spec.colDelta == 0) return;
            XMLNode colsNode = rootNode.child("cols");
            if (colsNode.empty()) return;

            const bool reverse = (spec.colDelta > 0);
            XMLNode    colNode = reverse ? colsNode.last_child_of_type(pugi::node_element)
                                         : colsNode.first_child_of_type(pugi::node_element);
            while (!colNode.empty()) {
                XMLNode next   = reverse ? colNode.previous_sibling_of_type(pugi::node_element)
                                         : colNode.next_sibling_of_type(pugi::node_element);
                auto    minVal = static_cast<uint16_t>(colNode.attribute("min").as_uint());
                auto    maxVal = static_cast<uint16_t>(colNode.attribute("max").as_uint());
                if (minVal >= 1 && maxVal >= minVal) {
                    if (!spec.shiftColSpan(minVal, maxVal)) {
                        colsNode.remove_child(colNode);
                    }
                    else {
                        colNode.attribute("min").set_value(minVal);
                        colNode.attribute("max").set_value(maxVal);
                    }
                }
                colNode = next;
            }
            if (colsNode.first_child_of_type(pugi::node_element).empty()) rootNode.remove_child(colsNode);
        }

        // Single-pass column deletion + shift per row.
        void shiftSheetDataCols(XMLNode rootNode, XMLNode sheetData, const XLShiftSpec& spec)
        {
            if (spec.colDelta == 0) return;
            if (!sheetData.empty()) {
                for (XMLNode rowNode = sheetData.first_child_of_type(pugi::node_element); !rowNode.empty();
                     rowNode         = rowNode.next_sibling_of_type(pugi::node_element))
                {
                    if (spec.colDelta < 0) {
                        const uint32_t delEnd   = static_cast<uint32_t>(spec.fromCol) + static_cast<uint32_t>(-spec.colDelta) - 1;
                        XMLNode        cellNode = rowNode.first_child_of_type(pugi::node_element);
                        while (!cellNode.empty()) {
                            XMLNode          next    = cellNode.next_sibling_of_type(pugi::node_element);
                            std::string_view cellRef = cellNode.attribute("r").value();
                            auto             pc      = parseCoord(cellRef);
                            if (pc && pc->hasCol && pc->hasRow) {
                                if (pc->col >= spec.fromCol && pc->col <= delEnd) {
                                    rowNode.remove_child(cellNode);
                                }
                                else if (pc->col > delEnd) {
                                    pc->col = static_cast<uint16_t>(static_cast<int64_t>(pc->col) + spec.colDelta);
                                    std::string newRef = formatCoord(*pc);
                                    cellNode.attribute("r").set_value(newRef.c_str());
                                }
                            }
                            cellNode = next;
                        }
                    }
                    else {
                        XMLNode cellNode = rowNode.last_child_of_type(pugi::node_element);
                        while (!cellNode.empty()) {
                            XMLNode          prev    = cellNode.previous_sibling_of_type(pugi::node_element);
                            std::string_view cellRef = cellNode.attribute("r").value();
                            auto             pc      = parseCoord(cellRef);
                            if (pc && pc->hasCol && pc->hasRow && pc->col >= spec.fromCol) {
                                pc->col = static_cast<uint16_t>(
                                    std::min<int64_t>(OpenXLSX::MAX_COLS, static_cast<int64_t>(pc->col) + spec.colDelta));
                                std::string newRef = formatCoord(*pc);
                                cellNode.attribute("r").set_value(newRef.c_str());
                            }
                            cellNode = prev;
                        }
                    }
                }
            }
            shiftColsNode(rootNode, spec);
        }

        void shiftFormulasInSheet(XMLNode            sheetData,
                                  const XLShiftSpec& spec,
                                  std::string_view   targetSheet,
                                  bool               isSameSheet)
        {
            if (sheetData.empty()) return;
            for (XMLNode rowNode = sheetData.first_child_of_type(pugi::node_element); !rowNode.empty();
                 rowNode         = rowNode.next_sibling_of_type(pugi::node_element))
            {
                for (XMLNode cellNode = rowNode.first_child_of_type(pugi::node_element); !cellNode.empty();
                     cellNode         = cellNode.next_sibling_of_type(pugi::node_element))
                {
                    XMLNode fNode = cellNode.child("f");
                    if (fNode.empty()) continue;

                    if (isSameSheet) {
                        XMLAttribute refAttr = fNode.attribute("ref");
                        if (!refAttr.empty()) {
                            auto shiftedRef = shiftLocalRefOrRange(refAttr.value(), spec);
                            if (shiftedRef) refAttr.set_value(shiftedRef->c_str());
                            else fNode.remove_attribute("ref");
                        }
                    }

                    std::string_view formula = fNode.text().get();
                    if (!formula.empty()) {
                        std::string shifted = shiftFormulaString(formula, spec, targetSheet, isSameSheet);
                        if (shifted != formula) {
                            fNode.text().set(shifted.c_str());
                            cellNode.remove_child("v");    // invalidate stale cached formula result
                        }
                    }
                }
            }
        }

        void shiftDrawingAnchors(XLWorksheet& ws, XLWorksheetImpl& impl, const XLShiftSpec& spec)
        {
            if (!impl.m_drawing.valid() && !ws.hasDrawing()) return;
            XMLNode root = ws.drawing().xmlDocument().document_element();
            if (root.empty()) return;

            const uint32_t fromRow0 = (spec.fromRow > 0) ? spec.fromRow - 1 : 0;
            const uint16_t fromCol0 = (spec.fromCol > 0) ? spec.fromCol - 1 : 0;

            for (XMLNode anchor = root.first_child_of_type(pugi::node_element); !anchor.empty();
                 anchor         = anchor.next_sibling_of_type(pugi::node_element))
            {
                for (const char* child : {"xdr:from", "xdr:to"}) {
                    XMLNode an = anchor.child(child);
                    if (an.empty()) continue;

                    XMLNode rowN = an.child("xdr:row");
                    if (!rowN.empty() && spec.rowDelta != 0) {
                        auto r = static_cast<uint32_t>(rowN.text().as_uint());
                        if (r >= fromRow0) {
                            int64_t newR = static_cast<int64_t>(r) + spec.rowDelta;
                            if (newR < static_cast<int64_t>(fromRow0) && spec.rowDelta < 0) newR = fromRow0;
                            if (newR < 0) newR = 0;
                            rowN.text().set(static_cast<unsigned int>(newR));
                        }
                    }
                    XMLNode colN = an.child("xdr:col");
                    if (!colN.empty() && spec.colDelta != 0) {
                        auto co = static_cast<uint16_t>(colN.text().as_uint());
                        if (co >= fromCol0) {
                            int64_t newC = static_cast<int64_t>(co) + spec.colDelta;
                            if (newC < static_cast<int64_t>(fromCol0) && spec.colDelta < 0) newC = fromCol0;
                            if (newC < 0) newC = 0;
                            colN.text().set(static_cast<unsigned int>(newC));
                        }
                    }
                }
            }
        }

        void shiftDataValidations(XMLNode rootNode, const XLShiftSpec& spec, std::string_view sheetName)
        {
            XMLNode dvNode = rootNode.child("dataValidations");
            if (dvNode.empty()) return;

            XMLNode dv = dvNode.first_child_of_type(pugi::node_element);
            while (!dv.empty()) {
                XMLNode      next      = dv.next_sibling_of_type(pugi::node_element);
                XMLAttribute sqrefAttr = dv.attribute("sqref");
                if (!sqrefAttr.empty()) {
                    std::string newSqref = shiftSqref(sqrefAttr.value(), spec);
                    if (newSqref.empty()) {
                        dvNode.remove_child(dv);
                        dv = next;
                        continue;
                    }
                    sqrefAttr.set_value(newSqref.c_str());
                }
                for (const char* tag : {"formula1", "formula2"}) {
                    XMLNode fn = dv.child(tag);
                    if (!fn.empty()) {
                        std::string_view raw = fn.text().get();
                        if (!raw.empty()) {
                            std::string shifted = shiftFormulaString(raw, spec, sheetName, true);
                            if (shifted != raw) fn.text().set(shifted.c_str());
                        }
                    }
                }
                dv = next;
            }

            if (dvNode.first_child_of_type(pugi::node_element).empty()) {
                rootNode.remove_child(dvNode);
            }
            else if (auto countAttr = dvNode.attribute("count"); !countAttr.empty()) {
                size_t cnt = 0;
                for (XMLNode n = dvNode.first_child_of_type(pugi::node_element); !n.empty(); n = n.next_sibling_of_type(pugi::node_element))
                    ++cnt;
                countAttr.set_value(static_cast<unsigned int>(cnt));
            }
        }

        void shiftAutoFilter(XMLNode rootNode, const XLShiftSpec& spec)
        {
            XMLNode afNode = rootNode.child("autoFilter");
            if (afNode.empty()) return;
            XMLAttribute refAttr = afNode.attribute("ref");
            if (refAttr.empty()) return;

            auto shifted = shiftLocalRefOrRange(refAttr.value(), spec);
            if (shifted) refAttr.set_value(shifted->c_str());
            else rootNode.remove_child(afNode);
        }

        void shiftConditionalFormattings(XMLNode rootNode, const XLShiftSpec& spec, std::string_view sheetName)
        {
            XMLNode cf = rootNode.child("conditionalFormatting");
            while (!cf.empty()) {
                XMLNode      next      = cf.next_sibling("conditionalFormatting");
                XMLAttribute sqrefAttr = cf.attribute("sqref");
                if (!sqrefAttr.empty()) {
                    std::string newSqref = shiftSqref(sqrefAttr.value(), spec);
                    if (newSqref.empty()) {
                        rootNode.remove_child(cf);
                        cf = next;
                        continue;
                    }
                    sqrefAttr.set_value(newSqref.c_str());
                }
                for (XMLNode rule : cf.children("cfRule")) {
                    for (XMLNode fNode : rule.children("formula")) {
                        std::string_view raw = fNode.text().get();
                        if (!raw.empty()) {
                            std::string shifted = shiftFormulaString(raw, spec, sheetName, true);
                            if (shifted != raw) fNode.text().set(shifted.c_str());
                        }
                    }
                }
                cf = next;
            }

            // Also shift x14:conditionalFormattings inside <extLst>
            if (XMLNode extLst = rootNode.child("extLst"); !extLst.empty()) {
                for (XMLNode ext : extLst.children("ext")) {
                    XMLNode x14cfs = ext.child("x14:conditionalFormattings");
                    if (x14cfs.empty()) continue;
                    XMLNode x14cf = x14cfs.child("x14:conditionalFormatting");
                    while (!x14cf.empty()) {
                        XMLNode next  = x14cf.next_sibling("x14:conditionalFormatting");
                        XMLNode sqref = x14cf.child("xm:sqref");
                        if (!sqref.empty()) {
                            std::string newSqref = shiftSqref(sqref.text().get(), spec);
                            if (newSqref.empty()) {
                                x14cfs.remove_child(x14cf);
                                x14cf = next;
                                continue;
                            }
                            sqref.text().set(newSqref.c_str());
                        }
                        for (XMLNode rule : x14cf.children("x14:cfRule")) {
                            for (XMLNode fNode : rule.children("xm:f")) {
                                std::string_view raw = fNode.text().get();
                                if (!raw.empty()) {
                                    std::string shifted = shiftFormulaString(raw, spec, sheetName, true);
                                    if (shifted != raw) fNode.text().set(shifted.c_str());
                                }
                            }
                        }
                        x14cf = next;
                    }
                }
            }
        }

        void shiftHyperlinks(XMLNode rootNode, const XLShiftSpec& spec)
        {
            XMLNode linksNode = rootNode.child("hyperlinks");
            if (linksNode.empty()) return;

            XMLNode link = linksNode.first_child_of_type(pugi::node_element);
            while (!link.empty()) {
                XMLNode      next    = link.next_sibling_of_type(pugi::node_element);
                XMLAttribute refAttr = link.attribute("ref");
                if (!refAttr.empty()) {
                    auto shifted = shiftLocalRefOrRange(refAttr.value(), spec);
                    if (shifted) refAttr.set_value(shifted->c_str());
                    else linksNode.remove_child(link);
                }
                link = next;
            }
            if (linksNode.first_child_of_type(pugi::node_element).empty()) rootNode.remove_child(linksNode);
        }

        void shiftComments(XLWorksheet& ws, XLWorksheetImpl& impl, const XLShiftSpec& spec)
        {
            if (impl.m_comments.valid() || ws.hasComments()) {
                ws.comments().shiftRefs(spec.rowDelta, spec.colDelta, spec.fromRow, spec.fromCol);
            }
            if (impl.m_threadedComments.valid() || ws.hasThreadedComments()) {
                XMLNode tcRoot = ws.threadedComments().xmlDocument().document_element();
                if (!tcRoot.empty()) {
                    XMLNode node = tcRoot.first_child_of_type(pugi::node_element);
                    while (!node.empty()) {
                        XMLNode      next    = node.next_sibling_of_type(pugi::node_element);
                        XMLAttribute refAttr = node.attribute("ref");
                        if (!refAttr.empty()) {
                            auto shifted = shiftLocalRefOrRange(refAttr.value(), spec);
                            if (shifted) refAttr.set_value(shifted->c_str());
                            else tcRoot.remove_child(node);
                        }
                        node = next;
                    }
                }
            }
        }

        void shiftTables(XLWorksheet& ws, XMLNode rootNode, const XLShiftSpec& spec)
        {
            if (rootNode.child("tableParts").empty()) return;
            auto& tbls = ws.tables();
            for (size_t i = 0; i < tbls.count(); ++i) {
                auto    tbl     = tbls[i];
                XMLNode tblRoot = tbl.xmlDocument().document_element();
                if (tblRoot.empty()) continue;
                if (auto refAttr = tblRoot.attribute("ref"); !refAttr.empty()) {
                    if (auto shifted = shiftLocalRefOrRange(refAttr.value(), spec)) {
                        refAttr.set_value(shifted->c_str());
                    }
                }
                if (XMLNode af = tblRoot.child("autoFilter"); !af.empty()) {
                    if (auto afRef = af.attribute("ref"); !afRef.empty()) {
                        if (auto shifted = shiftLocalRefOrRange(afRef.value(), spec)) {
                            afRef.set_value(shifted->c_str());
                        }
                    }
                }
            }
        }

        void shiftSparklines(XMLNode rootNode, const XLShiftSpec& spec, std::string_view sheetName)
        {
            XMLNode extLst = rootNode.child("extLst");
            if (extLst.empty()) return;
            for (XMLNode ext : extLst.children("ext")) {
                XMLNode groups = ext.child("x14:sparklineGroups");
                if (groups.empty()) continue;
                for (XMLNode grp : groups.children("x14:sparklineGroup")) {
                    XMLNode sparklines = grp.child("x14:sparklines");
                    if (sparklines.empty()) continue;
                    XMLNode sl = sparklines.child("x14:sparkline");
                    while (!sl.empty()) {
                        XMLNode next = sl.next_sibling("x14:sparkline");
                        if (XMLNode sqref = sl.child("xm:sqref"); !sqref.empty()) {
                            std::string newSqref = shiftSqref(sqref.text().get(), spec);
                            if (newSqref.empty()) {
                                sparklines.remove_child(sl);
                                sl = next;
                                continue;
                            }
                            sqref.text().set(newSqref.c_str());
                        }
                        if (XMLNode fNode = sl.child("xm:f"); !fNode.empty()) {
                            std::string_view raw = fNode.text().get();
                            if (!raw.empty()) {
                                std::string shifted = shiftFormulaString(raw, spec, sheetName, true);
                                if (shifted != raw) fNode.text().set(shifted.c_str());
                            }
                        }
                        sl = next;
                    }
                }
            }
        }

        void shiftCrossSheetAndDefinedNames(XLWorksheet& ws, const XLShiftSpec& spec, std::string_view currentSheet)
        {
            XLDocument& doc = ws.parentDoc();
            XLWorkbook  wb  = doc.workbook();

            // 1. Shift formulas on other worksheets referencing currentSheet
            for (const auto& otherName : wb.worksheetNames()) {
                if (asciiCaseInsensitiveEqual(otherName, currentSheet)) continue;
                auto otherWs = wb.worksheet(otherName);
                if (otherWs.isStreamedSheet()) continue;
                XMLNode otherSheetData = otherWs.xmlDocument().document_element().child("sheetData");
                if (otherSheetData.empty()) continue;

                materializeAffectedSharedFormulas(otherSheetData, ws.sharedStrings(), doc, spec, currentSheet, false);
                shiftFormulasInSheet(otherSheetData, spec, currentSheet, false);
            }

            // 2. Shift workbook <definedNames> referencing currentSheet
            XMLNode definedNames = wb.xmlDocument().document_element().child("definedNames");
            if (!definedNames.empty()) {
                for (XMLNode dn = definedNames.first_child_of_type(pugi::node_element); !dn.empty();
                     dn         = dn.next_sibling_of_type(pugi::node_element))
                {
                    std::string_view raw = dn.text().get();
                    if (raw.empty() || raw.find('!') == std::string_view::npos) continue;
                    std::string shifted = shiftFormulaString(raw, spec, currentSheet, false);
                    if (shifted != raw) dn.text().set(shifted.c_str());
                }
            }
        }
    }    // namespace

    bool XLWorksheet::insertRow(uint32_t rowNumber, uint32_t count)
    {
        if (rowNumber < 1 || count == 0) throw XLInputError("XLWorksheet::insertRow: rowNumber must be >= 1 and count > 0");

        m_dimensionDirty = true;
        m_hintRowNumber  = 0;
        m_hintRowNode    = XMLNode{};
        m_hintColNumber  = 0;
        m_hintCellNode   = XMLNode{};

        const XLShiftSpec spec{static_cast<int32_t>(count), 0, rowNumber, 1};
        const std::string sheetName = name();
        XMLNode           rootNode  = xmlDocument().document_element();
        XMLNode           sheetData = rootNode.child("sheetData");

        materializeAffectedSharedFormulas(sheetData, sharedStrings(), parentDoc(), spec, sheetName, true);
        shiftSheetDataRows(sheetData, spec);

        if (m_impl->m_merges.valid() || !rootNode.child("mergeCells").empty()) merges().shiftRows(spec.rowDelta, spec.fromRow);

        shiftFormulasInSheet(sheetData, spec, sheetName, true);
        shiftDrawingAnchors(*this, *m_impl, spec);
        shiftDataValidations(rootNode, spec, sheetName);
        shiftAutoFilter(rootNode, spec);
        shiftConditionalFormattings(rootNode, spec, sheetName);
        shiftHyperlinks(rootNode, spec);
        shiftComments(*this, *m_impl, spec);
        shiftTables(*this, rootNode, spec);
        shiftSparklines(rootNode, spec, sheetName);
        shiftCrossSheetAndDefinedNames(*this, spec, sheetName);

        parentDoc().cmdResetCalcChain();
        parentDoc().cmdSetFullCalcOnLoad();
        parentDoc().notifyCellChanged(sheetName, 0, 0, true);
        return true;
    }

    bool XLWorksheet::deleteRow(uint32_t rowNumber, uint32_t count)
    {
        if (rowNumber < 1 || count == 0) throw XLInputError("XLWorksheet::deleteRow: rowNumber must be >= 1 and count > 0");

        m_dimensionDirty = true;
        m_hintRowNumber  = 0;
        m_hintRowNode    = XMLNode{};
        m_hintColNumber  = 0;
        m_hintCellNode   = XMLNode{};

        const XLShiftSpec spec{-static_cast<int32_t>(count), 0, rowNumber, 1};
        const std::string sheetName = name();
        XMLNode           rootNode  = xmlDocument().document_element();
        XMLNode           sheetData = rootNode.child("sheetData");

        materializeAffectedSharedFormulas(sheetData, sharedStrings(), parentDoc(), spec, sheetName, true);
        shiftSheetDataRows(sheetData, spec);

        if (m_impl->m_merges.valid() || !rootNode.child("mergeCells").empty()) merges().shiftRows(spec.rowDelta, spec.fromRow);

        shiftFormulasInSheet(sheetData, spec, sheetName, true);
        shiftDrawingAnchors(*this, *m_impl, spec);
        shiftDataValidations(rootNode, spec, sheetName);
        shiftAutoFilter(rootNode, spec);
        shiftConditionalFormattings(rootNode, spec, sheetName);
        shiftHyperlinks(rootNode, spec);
        shiftComments(*this, *m_impl, spec);
        shiftTables(*this, rootNode, spec);
        shiftSparklines(rootNode, spec, sheetName);
        shiftCrossSheetAndDefinedNames(*this, spec, sheetName);

        parentDoc().cmdResetCalcChain();
        parentDoc().cmdSetFullCalcOnLoad();
        parentDoc().notifyCellChanged(sheetName, 0, 0, true);
        return true;
    }

    bool XLWorksheet::insertColumn(uint16_t colNumber, uint16_t count)
    {
        if (colNumber < 1 || count == 0) throw XLInputError("XLWorksheet::insertColumn: colNumber must be >= 1 and count > 0");

        m_dimensionDirty = true;
        m_hintRowNumber  = 0;
        m_hintRowNode    = XMLNode{};
        m_hintColNumber  = 0;
        m_hintCellNode   = XMLNode{};

        const XLShiftSpec spec{0, static_cast<int32_t>(count), 1, colNumber};
        const std::string sheetName = name();
        XMLNode           rootNode  = xmlDocument().document_element();
        XMLNode           sheetData = rootNode.child("sheetData");

        materializeAffectedSharedFormulas(sheetData, sharedStrings(), parentDoc(), spec, sheetName, true);
        shiftSheetDataCols(rootNode, sheetData, spec);

        if (m_impl->m_merges.valid() || !rootNode.child("mergeCells").empty()) merges().shiftCols(spec.colDelta, spec.fromCol);

        shiftFormulasInSheet(sheetData, spec, sheetName, true);
        shiftDrawingAnchors(*this, *m_impl, spec);
        shiftDataValidations(rootNode, spec, sheetName);
        shiftAutoFilter(rootNode, spec);
        shiftConditionalFormattings(rootNode, spec, sheetName);
        shiftHyperlinks(rootNode, spec);
        shiftComments(*this, *m_impl, spec);
        shiftTables(*this, rootNode, spec);
        shiftSparklines(rootNode, spec, sheetName);
        shiftCrossSheetAndDefinedNames(*this, spec, sheetName);

        parentDoc().cmdResetCalcChain();
        parentDoc().cmdSetFullCalcOnLoad();
        parentDoc().notifyCellChanged(sheetName, 0, 0, true);
        return true;
    }

    bool XLWorksheet::deleteColumn(uint16_t colNumber, uint16_t count)
    {
        if (colNumber < 1 || count == 0) throw XLInputError("XLWorksheet::deleteColumn: colNumber must be >= 1 and count > 0");

        m_dimensionDirty = true;
        m_hintRowNumber  = 0;
        m_hintRowNode    = XMLNode{};
        m_hintColNumber  = 0;
        m_hintCellNode   = XMLNode{};

        const XLShiftSpec spec{0, -static_cast<int32_t>(count), 1, colNumber};
        const std::string sheetName = name();
        XMLNode           rootNode  = xmlDocument().document_element();
        XMLNode           sheetData = rootNode.child("sheetData");

        materializeAffectedSharedFormulas(sheetData, sharedStrings(), parentDoc(), spec, sheetName, true);
        shiftSheetDataCols(rootNode, sheetData, spec);

        if (m_impl->m_merges.valid() || !rootNode.child("mergeCells").empty()) merges().shiftCols(spec.colDelta, spec.fromCol);

        shiftFormulasInSheet(sheetData, spec, sheetName, true);
        shiftDrawingAnchors(*this, *m_impl, spec);
        shiftDataValidations(rootNode, spec, sheetName);
        shiftAutoFilter(rootNode, spec);
        shiftConditionalFormattings(rootNode, spec, sheetName);
        shiftHyperlinks(rootNode, spec);
        shiftComments(*this, *m_impl, spec);
        shiftTables(*this, rootNode, spec);
        shiftSparklines(rootNode, spec, sheetName);
        shiftCrossSheetAndDefinedNames(*this, spec, sheetName);

        parentDoc().cmdResetCalcChain();
        parentDoc().cmdSetFullCalcOnLoad();
        parentDoc().notifyCellChanged(sheetName, 0, 0, true);
        return true;
    }
}    // namespace OpenXLSX

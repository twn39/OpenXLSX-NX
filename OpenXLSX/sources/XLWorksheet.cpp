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

#include "XLComments.hpp"
#include "XLDataValidation.hpp"
#include "XLDrawing.hpp"
#include "XLMergeCells.hpp"
#include "XLPivotTable.hpp"
#include "XLRelationships.hpp"
#include "XLStreamReader.hpp"
#include "XLStreamWriter.hpp"
#include "XLTables.hpp"
#include "XLThreadedComments.hpp"
#include "XLImageOptions.hpp"
#include "XLCellRange.hpp"
#include "XLDocument.hpp"
#include "XLException.hpp"
#include "XLFormulaEngine.hpp"
#include "XLUtilities.hpp"
#include <algorithm>
#include <charconv>
#include <chrono>
#include <filesystem>
#include <fstream>
#include <fmt/format.h>
#include <pugixml.hpp>
#include <random>
#include <sstream>

using namespace OpenXLSX;

#include "XLWorksheetImpl.hpp"

/**
 * @details The constructor does some slight reconfiguration of the XML file, in order to make parsing easier.
 */

XLWorksheet::XLWorksheet() : XLSheetBase(nullptr) {}

XLWorksheet::~XLWorksheet() = default;

XLWorksheet::XLWorksheet(XLXmlData* xmlData) : XLSheetBase(xmlData), m_impl(std::make_unique<XLWorksheetImpl>())
{
    if (xmlDocument().document_element().child("cols").type() != pugi::node_null) {
        auto currentNode = xmlDocument().document_element().child("cols").first_child_of_type(pugi::node_element);
        while (not currentNode.empty()) {
            uint16_t min{};
            uint16_t max{};

            std::string_view minStr = currentNode.attribute("min").value();
            std::string_view maxStr = currentNode.attribute("max").value();

            auto resMin = std::from_chars(minStr.data(), minStr.data() + minStr.size(), min);
            auto resMax = std::from_chars(maxStr.data(), maxStr.data() + maxStr.size(), max);

            if (resMin.ec != std::errc() || resMax.ec != std::errc()) {
                throw XLInternalError("Worksheet column min and/or max attributes are invalid.");
            }
            if (min != max) {
                currentNode.attribute("min").set_value(max);
                for (uint16_t i = min; i < max; i++) {
                    auto newnode = xmlDocument().document_element().child("cols").insert_child_before("col", currentNode);
                    auto attr    = currentNode.first_attribute();
                    while (not attr.empty()) {
                        newnode.append_attribute(attr.name()) = attr.value();
                        attr                                  = attr.next_attribute();
                    }
                    newnode.attribute("min") = i;
                    newnode.attribute("max") = i;
                }
            }
            currentNode = currentNode.next_sibling_of_type(pugi::node_element);
        }
    }
}


XLWorksheet::XLWorksheet(const XLWorksheet& other)
    : XLSheetBase(other)
{
    if (other.m_impl) {
        m_impl = std::make_unique<XLWorksheetImpl>(*other.m_impl);
    } else {
        m_impl = std::make_unique<XLWorksheetImpl>();
    }
}

XLWorksheet::XLWorksheet(XLWorksheet&& other) noexcept
    : XLSheetBase<XLWorksheet>(std::move(other)), m_impl(std::move(other.m_impl))
{
    m_hintRowNumber = other.m_hintRowNumber;
    m_hintRowNode   = std::move(other.m_hintRowNode);
    m_hintColNumber = other.m_hintColNumber;
    m_hintCellNode  = std::move(other.m_hintCellNode);

    other.m_hintRowNumber = 0;
    other.m_hintRowNode   = XMLNode{};
    other.m_hintColNumber = 0;
    other.m_hintCellNode  = XMLNode{};
}


XLWorksheet& XLWorksheet::operator=(const XLWorksheet& other)
{
    if (&other != this) {
        XLSheetBase::operator=(other);
        if (other.m_impl) {
            if (!m_impl) m_impl = std::make_unique<XLWorksheetImpl>();
            *m_impl = *other.m_impl;
        } else {
            m_impl.reset();
        }
        m_hintRowNumber = other.m_hintRowNumber;
        m_hintRowNode   = other.m_hintRowNode;
        m_hintColNumber = other.m_hintColNumber;
        m_hintCellNode  = other.m_hintCellNode;
    }
    return *this;
}


XLWorksheet& XLWorksheet::operator=(XLWorksheet&& other)
{
    if (&other != this) {
        XLSheetBase<XLWorksheet>::operator=(std::move(other));
        m_impl = std::move(other.m_impl); // Just move the pointer!
        
        m_hintRowNumber = other.m_hintRowNumber;
        m_hintRowNode   = std::move(other.m_hintRowNode);
        m_hintColNumber = other.m_hintColNumber;
        m_hintCellNode  = std::move(other.m_hintCellNode);

        other.m_hintRowNumber = 0;
        other.m_hintRowNode   = XMLNode{};
        other.m_hintColNumber = 0;
        other.m_hintCellNode  = XMLNode{};
    }
    return *this;
}

XLColor XLWorksheet::getColor_impl() const
{
    auto node = xmlDocument().document_element().child("sheetPr").child("tabColor");
    if (node.empty()) return XLColor();
    return XLColor(node.attribute("rgb").value());
}

void XLWorksheet::setColor_impl(const XLColor& color) { setTabColor(xmlDocument(), color); }

bool XLWorksheet::isSelected_impl() const { return tabIsSelected(xmlDocument()); }

void XLWorksheet::setSelected_impl(bool selected) { setTabSelected(xmlDocument(), selected); }

bool XLWorksheet::isActive_impl() const { return parentDoc().querySheetIsActive(relationshipID()); }

bool XLWorksheet::setActive_impl() { return parentDoc().cmdSetSheetActive(relationshipID()); }

XLCellAssignable XLWorksheet::cell(const std::string& ref) const { return cell(XLCellReference(ref)); }
XLCellAssignable XLWorksheet::cell(const XLCellReference& ref) const { return cell(ref.row(), ref.column()); }

XLCellAssignable XLWorksheet::cell(uint32_t rowNumber, uint16_t columnNumber) const
{
    if (columnNumber > m_maxColumn) m_maxColumn = columnNumber;
    const XMLNode rowNode  = getRowNode(xmlDocument().document_element().child("sheetData"), rowNumber, &m_hintRowNumber, &m_hintRowNode);
    const XMLNode cellNode = getCellNode(rowNode, columnNumber, rowNumber, {}, &m_hintColNumber, &m_hintCellNode);
    return XLCellAssignable(XLCell(cellNode, sharedStrings(), const_cast<XLWorksheet*>(this)));
}

XLCellAssignable XLWorksheet::findCell(const std::string& ref) const { return findCell(XLCellReference(ref)); }
XLCellAssignable XLWorksheet::findCell(const XLCellReference& ref) const { return findCell(ref.row(), ref.column()); }

XLCellAssignable XLWorksheet::findCell(uint32_t rowNumber, uint16_t columnNumber) const
{
    return XLCellAssignable(XLCell(findCellNode(findRowNode(xmlDocument().document_element().child("sheetData"), rowNumber), columnNumber),
                                   sharedStrings(), const_cast<XLWorksheet*>(this)));
}

XLCellRange XLWorksheet::range() const { return range(XLCellReference("A1"), lastCell()); }
XLCellRange XLWorksheet::range(const XLCellReference& topLeft, const XLCellReference& bottomRight) const
{
    if (bottomRight.column() > m_maxColumn) m_maxColumn = bottomRight.column();
    return XLCellRange(xmlDocument().document_element().child("sheetData"), topLeft, bottomRight, sharedStrings()); 
}

XLCellRange XLWorksheet::range(std::string const& topLeft, std::string const& bottomRight) const
{ return range(XLCellReference(topLeft), XLCellReference(bottomRight)); }

XLCellRange XLWorksheet::range(std::string const& rangeReference) const
{
    size_t pos = rangeReference.find_first_of(':');
    if (pos == std::string::npos) { return range(rangeReference, rangeReference); }
    std::string topLeft     = rangeReference.substr(0, pos);
    std::string bottomRight = rangeReference.substr(pos + 1);

    bool topIsCol    = std::all_of(topLeft.begin(), topLeft.end(), [](unsigned char c) { return std::isalpha(c); });
    bool bottomIsCol = std::all_of(bottomRight.begin(), bottomRight.end(), [](unsigned char c) { return std::isalpha(c); });
    if (topIsCol && bottomIsCol) { return range(topLeft + "1", bottomRight + std::to_string(OpenXLSX::MAX_ROWS)); }

    bool topIsRow    = std::all_of(topLeft.begin(), topLeft.end(), [](unsigned char c) { return std::isdigit(c); });
    bool bottomIsRow = std::all_of(bottomRight.begin(), bottomRight.end(), [](unsigned char c) { return std::isdigit(c); });
    if (topIsRow && bottomIsRow) { return range("A" + topLeft, XLCellReference::columnAsString(OpenXLSX::MAX_COLS) + bottomRight); }

    return range(topLeft, bottomRight);
}

XLRowRange XLWorksheet::rows() const
{
    const auto sheetDataNode = xmlDocument().document_element().child("sheetData");
    return XLRowRange(sheetDataNode,
                      1,
                      (sheetDataNode.last_child_of_type(pugi::node_element).empty()
                           ? 1
                           : static_cast<uint32_t>(sheetDataNode.last_child_of_type(pugi::node_element).attribute("r").as_ullong())),
                      sharedStrings());
}

XLRowRange XLWorksheet::rows(uint32_t rowCount) const
{ return XLRowRange(xmlDocument().document_element().child("sheetData"), 1, rowCount, sharedStrings()); }

XLRowRange XLWorksheet::rows(uint32_t firstRow, uint32_t lastRow) const
{ return XLRowRange(xmlDocument().document_element().child("sheetData"), firstRow, lastRow, sharedStrings()); }

void XLWorksheet::appendRow(const std::vector<XLCellValue>& values) { row(rowCount() + 1).values() = values; }

XLRow XLWorksheet::row(uint32_t rowNumber) const
{ return XLRow{getRowNode(xmlDocument().document_element().child("sheetData"), rowNumber), sharedStrings()}; }

XLColumn XLWorksheet::column(uint16_t columnNumber) const
{
    using namespace std::literals::string_literals;
    if (columnNumber < 1 or columnNumber > OpenXLSX::MAX_COLS)
        throw XLException("XLWorksheet::column: columnNumber "s + std::to_string(columnNumber) + " is outside allowed range [1;"s +
                          std::to_string(MAX_COLS) + "]"s);

    if (xmlDocument().document_element().child("cols").empty())
        xmlDocument().document_element().insert_child_before("cols", xmlDocument().document_element().child("sheetData"));

    auto columnNode = xmlDocument().document_element().child("cols").find_child([&](const XMLNode node) {
        return (columnNumber >= node.attribute("min").as_int() and columnNumber <= node.attribute("max").as_int()) ||
               node.attribute("min").as_int() > columnNumber;
    });

    uint16_t minColumn{};
    uint16_t maxColumn{};
    if (not columnNode.empty()) {
        minColumn = static_cast<uint16_t>(columnNode.attribute("min").as_int());
        maxColumn = static_cast<uint16_t>(columnNode.attribute("max").as_int());
    }

    if (not columnNode.empty() and (minColumn == columnNumber) and (maxColumn == columnNumber)) {}
    else if (not columnNode.empty() and (columnNumber >= minColumn) and (minColumn != maxColumn)) {
        columnNode.attribute("min").set_value(maxColumn);
        for (int i = minColumn; i < maxColumn; ++i) {
            auto node = xmlDocument().document_element().child("cols").insert_copy_before(columnNode, columnNode);
            node.attribute("min").set_value(i);
            node.attribute("max").set_value(i);
        }
        while (not columnNode.empty() and columnNode.attribute("min").as_int() != columnNumber)
            columnNode = columnNode.previous_sibling_of_type(pugi::node_element);
        if (columnNode.empty())
            throw XLInternalError("XLWorksheet::"s + __func__ + ": column node for index "s + std::to_string(columnNumber) +
                                  "not found after splitting column nodes"s);
    }
    else if (not columnNode.empty() and minColumn > columnNumber) {
        columnNode                                 = xmlDocument().document_element().child("cols").insert_child_before("col", columnNode);
        columnNode.append_attribute("min")         = columnNumber;
        columnNode.append_attribute("max")         = columnNumber;
        columnNode.append_attribute("width")       = 9.8;
        columnNode.append_attribute("customWidth") = 0;
    }
    else if (columnNode.empty()) {
        columnNode                                 = xmlDocument().document_element().child("cols").append_child("col");
        columnNode.append_attribute("min")         = columnNumber;
        columnNode.append_attribute("max")         = columnNumber;
        columnNode.append_attribute("width")       = 9.8;
        columnNode.append_attribute("customWidth") = 0;
    }

    if (columnNode.empty()) {
        using namespace std::literals::string_literals;
        throw XLInternalError("XLWorksheet::"s + __func__ + ": was unable to find or create node for column "s +
                              std::to_string(columnNumber));
    }
    return XLColumn(columnNode);
}

XLColumn XLWorksheet::column(std::string const& columnRef) const { return column(XLCellReference::columnAsNumber(columnRef)); }

void XLWorksheet::setAutoFilter(const XLCellRange& range)
{
    XMLNode docElement     = xmlDocument().document_element();
    XMLNode autoFilterNode = docElement.child("autoFilter");
    if (autoFilterNode.empty()) { autoFilterNode = ensureChild(docElement, "autoFilter", m_nodeOrder); }
    setAttr(autoFilterNode, "ref", range.address());
}

void XLWorksheet::clearAutoFilter() { xmlDocument().document_element().remove_child("autoFilter"); }
bool XLWorksheet::hasAutoFilter() const { return !xmlDocument().document_element().child("autoFilter").empty(); }

std::string XLWorksheet::autoFilter() const
{
    XMLNode autoFilterNode = xmlDocument().document_element().child("autoFilter");
    if (autoFilterNode.empty()) return "";
    return autoFilterNode.attribute("ref").value();
}

XLAutoFilter XLWorksheet::autofilterObject() const
{
    XMLNode autoFilterNode = xmlDocument().document_element().child("autoFilter");
    return XLAutoFilter(autoFilterNode);
}

void XLWorksheet::addSortCondition(const std::string& ref, uint16_t colId, bool descending)
{
    XMLNode rootNode       = xmlDocument().document_element();
    XMLNode autoFilterNode = rootNode.child("autoFilter");
    if (autoFilterNode.empty()) {
        autoFilterNode                         = ensureChild(rootNode, "autoFilter", m_nodeOrder);
        autoFilterNode.append_attribute("ref") = ref.c_str();
    }

    XMLNode sortStateNode = ensureChild(autoFilterNode, "sortState");
    setAttr(sortStateNode, "ref", ref.c_str());

    // The ref string for a specific column should be just that column in the range, excluding the header
    std::string colRef = XLCellReference::columnAsString(XLCellReference(ref.substr(0, ref.find(':'))).column() + colId) +
                         std::to_string(XLCellReference(ref.substr(0, ref.find(':'))).row() + 1) + ":" +
                         XLCellReference::columnAsString(XLCellReference(ref.substr(0, ref.find(':'))).column() + colId) +
                         std::to_string(XLCellReference(ref.substr(ref.find(':') + 1)).row());

    XMLNode sortConditionNode                 = sortStateNode.append_child("sortCondition");
    sortConditionNode.append_attribute("ref") = colRef.c_str();
    if (descending) { sortConditionNode.append_attribute("descending") = "1"; }
}

void XLWorksheet::applyAutoFilter()
{
    XLAutoFilter filter = autofilterObject();
    if (!filter) return;

    std::string ref = filter.ref();
    if (ref.empty()) return;

    XLCellRange filterRange = range(XLCellReference(ref.substr(0, ref.find(':'))), XLCellReference(ref.substr(ref.find(':') + 1)));

    // Default assumption is that the first row is the header row
    uint32_t firstRow = filterRange.topLeft().row();
    uint32_t lastRow  = filterRange.bottomRight().row();
    uint16_t firstCol = filterRange.topLeft().column();
    uint16_t lastCol  = filterRange.bottomRight().column();

    // Iterate through all rows in the data area (skipping header)
    for (uint32_t rowIdx = firstRow + 1; rowIdx <= lastRow; ++rowIdx) {
        bool rowMatches = true;

        // Check each column's filter conditions
        for (uint16_t colIdx = firstCol; colIdx <= lastCol; ++colIdx) {
            uint16_t filterColId = colIdx - firstCol;

            // Optimization: check if there are actually any filter conditions
            XMLNode realColNode;
            for (auto child : xmlDocument().document_element().child("autoFilter").children("filterColumn")) {
                if (child.attribute("colId").as_uint() == filterColId) {
                    realColNode = child;
                    break;
                }
            }

            if (realColNode.empty()) continue;    // No filters on this column

            std::string cellValue  = cell(rowIdx, colIdx).value().getString();
            bool        colMatches = false;

            // 1. Basic Value Filters (<filters><filter val="..."/></filters>)
            XMLNode filtersNode = realColNode.child("filters");
            if (!filtersNode.empty()) {
                colMatches = false;
                for (XMLNode f : filtersNode.children("filter")) {
                    if (f.attribute("val").value() == cellValue) {
                        colMatches = true;
                        break;
                    }
                }
            }
            
            // 2. Custom Filters (<customFilters and="1">...)
            XMLNode customFiltersNode = realColNode.child("customFilters");
            if (!customFiltersNode.empty()) {
                bool isAnd = customFiltersNode.attribute("and").as_bool(false);
                bool matchedFirst = false;
                bool matchedSecond = false;
                
                auto evaluateCustomFilter = [](XMLNode f, const std::string& cvStr) -> bool {
                    if (f.empty()) return false;
                    std::string op = f.attribute("operator").value();
                    std::string valStr = f.attribute("val").value();
                    if (op.empty()) op = "equal"; // Default if omitted
                    
                    try {
                        double cv = std::stod(cvStr);
                        double thresh = std::stod(valStr);
                        if (op == "equal") return cv == thresh;
                        if (op == "notEqual") return cv != thresh;
                        if (op == "greaterThan") return cv > thresh;
                        if (op == "greaterThanOrEqual") return cv >= thresh;
                        if (op == "lessThan") return cv < thresh;
                        if (op == "lessThanOrEqual") return cv <= thresh;
                    } catch(...) {
                        // String comparison fallback
                        if (op == "equal") return cvStr == valStr;
                        if (op == "notEqual") return cvStr != valStr;
                    }
                    return false;
                };

                auto childIt = customFiltersNode.children("customFilter").begin();
                if (childIt != customFiltersNode.children("customFilter").end()) {
                    matchedFirst = evaluateCustomFilter(*childIt, cellValue);
                    ++childIt;
                    if (childIt != customFiltersNode.children("customFilter").end()) {
                        matchedSecond = evaluateCustomFilter(*childIt, cellValue);
                        colMatches = isAnd ? (matchedFirst && matchedSecond) : (matchedFirst || matchedSecond);
                    } else {
                        colMatches = matchedFirst; // Only 1 condition
                    }
                }
            }

            if ((!filtersNode.empty() || !customFiltersNode.empty()) && !colMatches) {
                rowMatches = false;
                break;
            }
        }

        if (rowMatches) { row(rowIdx).setHidden(false); }
        else {
            row(rowIdx).setHidden(true);
        }
    }
}

XLCellReference XLWorksheet::lastCell() const noexcept { return {rowCount(), columnCount()}; }

uint16_t XLWorksheet::columnCount() const noexcept
{
    if (!m_dimensionDirty) {
        return m_maxColumn;
    }

    uint16_t   maxCount  = 0;
    XLRowRange rowsRange = rows();
    for (XLRowIterator rowIt = rowsRange.begin(); rowIt != rowsRange.end(); ++rowIt) {
        if (rowIt.rowExists()) {
            uint16_t cellCount = rowIt->cellCount();
            maxCount           = std::max(cellCount, maxCount);
        }
    }

    m_maxColumn      = maxCount;
    m_dimensionDirty = false;
    return maxCount;
}

uint32_t XLWorksheet::rowCount() const noexcept
{
    auto node = xmlDocument().document_element().child("sheetData").last_child_of_type(pugi::node_element);
    if (node.empty()) return 0;
    return static_cast<uint32_t>(node.attribute("r").as_ullong());
}

bool XLWorksheet::deleteRow(uint32_t rowNumber)
{
    m_dimensionDirty = true;
    // Invalidate hint cache
    m_hintRowNumber = 0; m_hintRowNode = XMLNode{};
    m_hintColNumber = 0; m_hintCellNode = XMLNode{};

    XMLNode row     = xmlDocument().document_element().child("sheetData").first_child_of_type(pugi::node_element);
    XMLNode lastRow = xmlDocument().document_element().child("sheetData").last_child_of_type(pugi::node_element);
    if (row.empty() or rowNumber < row.attribute("r").as_ullong() or rowNumber > lastRow.attribute("r").as_ullong()) return false;
    if (rowNumber - row.attribute("r").as_ullong() < lastRow.attribute("r").as_ullong() - rowNumber)
        while (not row.empty() and (row.attribute("r").as_ullong() < rowNumber)) row = row.next_sibling_of_type(pugi::node_element);
    else {
        row = lastRow;
        while (not row.empty() and (row.attribute("r").as_ullong() > rowNumber)) row = row.previous_sibling_of_type(pugi::node_element);
    }
    if (row.empty() or row.attribute("r").as_ullong() != rowNumber) return false;
    return xmlDocument().document_element().child("sheetData").remove_child(row);
}

void XLWorksheet::updateSheetName(const std::string& oldName, const std::string& newName)
{
    XMLNode sheetData = xmlDocument().document_element().child("sheetData");
    if (sheetData.empty()) return;

    bool changed = false;
    for (XMLNode row = sheetData.first_child_of_type(pugi::node_element); !row.empty();
         row         = row.next_sibling_of_type(pugi::node_element))
    {
        for (XMLNode cell = row.first_child_of_type(pugi::node_element); !cell.empty();
             cell         = cell.next_sibling_of_type(pugi::node_element))
        {
            XMLNode fNode = cell.child("f");
            if (fNode.empty()) continue;
            std::string_view raw = fNode.text().get();
            if (raw.empty() || raw.find('!') == std::string_view::npos) continue;
            std::string updated = rewriteSheetNameInFormula(raw, oldName, newName);
            if (updated != raw) {
                fNode.text().set(updated.c_str());
                changed = true;
            }
        }
    }
    if (changed) parentDoc().sharedFormulas(XLInternalAccess{}).erase(sheetData.internal_object());
}

void XLWorksheet::updateDimension()
{
    // Streamed sheets keep used-range in the temp/memory XML via XLStreamWriter::patchDimension.
    // Mutating the (possibly stale) DOM here would re-introduce O(n) materialization (P0b).
    if (m_xmlData && m_xmlData->m_isStreamed) return;

    uint32_t rows          = rowCount();
    uint16_t cols          = columnCount();
    auto     rootNode      = xmlDocument().document_element();
    auto     dimensionNode = rootNode.child("dimension");
    if (dimensionNode.empty()) dimensionNode = rootNode.prepend_child("dimension");
    dimensionNode.remove_children();
    if (rows == 0 || cols == 0) { dimensionNode.attribute("ref").set_value("A1"); }
    else {
        std::string ref  = "A1:" + XLCellReference::columnAsString(cols) + std::to_string(rows);
        auto        attr = dimensionNode.attribute("ref");
        if (attr.empty()) attr = dimensionNode.append_attribute("ref");
        attr.set_value(ref.c_str());
    }
}

void XLWorksheet::setStreamWriterOpen(bool open) noexcept
{
    if (m_xmlData) m_xmlData->m_streamWriterOpen = open;
}

void XLWorksheet::setStreamExtents(uint32_t lastRow, uint16_t maxCol) noexcept
{
    if (m_xmlData) {
        m_xmlData->m_streamLastRow = lastRow;
        m_xmlData->m_streamMaxCol  = maxCol;
    }
}

void XLWorksheet::setStreamMaterialization(std::string filePath, std::string memoryPayload) noexcept
{
    if (!m_xmlData) return;
    m_xmlData->m_isStreamed      = true;
    m_xmlData->m_streamFilePath  = std::move(filePath);
    m_xmlData->m_streamMemory    = std::move(memoryPayload);
}

bool XLWorksheet::isStreamedSheet() const noexcept { return m_xmlData && m_xmlData->m_isStreamed; }

std::string XLWorksheet::makeInternalLocation(std::string_view sheetName, std::string_view cellRef)
{
    std::string result;
    if (sheetName.find(' ') != std::string_view::npos) {
        result.reserve(sheetName.size() + cellRef.size() + 3);
        result += "'";
        result += sheetName;
        result += "'!";
        result += cellRef;
    }
    else {
        result.reserve(sheetName.size() + cellRef.size() + 1);
        result += sheetName;
        result += "!";
        result += cellRef;
    }
    return result;
}

uint16_t XLWorksheet::sheetXmlNumber() const
{
    constexpr const char* searchPattern = "xl/worksheets/sheet";
    std::string           xmlPath       = getXmlPath();
    size_t                pos           = xmlPath.find(searchPattern);
    if (pos == std::string::npos) return 0;
    pos += strlen(searchPattern);
    size_t pos2 = pos;
    while (std::isdigit(xmlPath[pos2])) ++pos2;
    if (pos2 == pos or xmlPath.substr(pos2) != ".xml") return 0;

    uint16_t         num = 0;
    std::string_view numStr(xmlPath.data() + pos, pos2 - pos);
    std::from_chars(numStr.data(), numStr.data() + numStr.size(), num);
    return num;
}

std::optional<XLCell> XLWorksheet::peekCell(const std::string& ref) const { return peekCell(XLCellReference(ref)); }
std::optional<XLCell> XLWorksheet::peekCell(const XLCellReference& ref) const { return peekCell(ref.row(), ref.column()); }

std::optional<XLCell> XLWorksheet::peekCell(uint32_t rowNumber, uint16_t columnNumber) const
{
    XMLNode cellNode = findCellNode(findRowNode(xmlDocument().document_element().child("sheetData"), rowNumber), columnNumber);
    if (!cellNode) return std::nullopt;
    return XLCell(cellNode, sharedStrings(), const_cast<XLWorksheet*>(this));
}

bool XLWorksheet::hasCell(uint32_t row, uint16_t col) const
{
    XMLNode cellNode = findCellNode(findRowNode(xmlDocument().document_element().child("sheetData"), row), col);
    return !cellNode.empty();
}

XLCellValue XLWorksheet::getCellValue(uint32_t row, uint16_t col) const
{
    auto c = peekCell(row, col);
    if (!c.has_value()) return XLCellValue();
    return c->value();
}

std::string XLWorksheet::getCellFormula(uint32_t row, uint16_t col) const
{
    auto c = peekCell(row, col);
    if (!c.has_value() || !c->hasFormula()) return "";
    return c->formula().get();
}

std::string XLWorksheet::sheetName() const
{
    return name();
}

void XLWorksheet::fetchRangeValues(const XLCellRange& range, std::vector<XLCellValue>& out) const
{
    for (const auto& c : range) {
        out.emplace_back(c.value());
    }
}

void XLWorksheet::addSparkline(const std::string& location, const std::string& dataRange, XLSparklineType type)
{
    XLSparklineOptions options;
    options.type = type;
    addSparkline(location, dataRange, options);
}

void XLWorksheet::addSparkline(const std::string& location, const std::string& dataRange, const XLSparklineOptions& options)
{
    XMLNode rootNode = xmlDocument().document_element();

    // Ensure x14 namespace is registered at the root worksheet level
    ensureAttr(rootNode, "xmlns:x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");

    // Add x14 to mc:Ignorable attribute
    auto ignorableAttr = rootNode.attribute("mc:Ignorable");
    if (!ignorableAttr.empty()) {
        std::string ignorable = ignorableAttr.value();
        if (ignorable.find("x14 ") == std::string::npos && ignorable.find(" x14") == std::string::npos && ignorable != "x14") {
            ignorableAttr.set_value((ignorable + " x14").c_str());
        }
    }
    else {
        setAttr(rootNode, "mc:Ignorable", "x14ac x14");
    }

    XMLNode extLst = ensureChild(rootNode, "extLst", m_nodeOrder);

    XMLNode extNode = extLst.find_child_by_attribute("ext", "uri", "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}");
    if (extNode.empty()) {
        extNode                         = extLst.append_child("ext");
        extNode.append_attribute("uri") = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
    }

    XMLNode sparklineGroups = extNode.child("x14:sparklineGroups");
    if (sparklineGroups.empty()) {
        sparklineGroups                              = extNode.append_child("x14:sparklineGroups");
        sparklineGroups.append_attribute("xmlns:xm") = "http://schemas.microsoft.com/office/excel/2006/main";
    }

    XMLNode sparklineGroup                                 = sparklineGroups.append_child("x14:sparklineGroup");
    sparklineGroup.append_attribute("displayEmptyCellsAs") = options.displayEmptyCellsAs.c_str();

    if (options.markers) sparklineGroup.append_attribute("markers").set_value("1");
    if (options.high) sparklineGroup.append_attribute("high").set_value("1");
    if (options.low) sparklineGroup.append_attribute("low").set_value("1");
    if (options.first) sparklineGroup.append_attribute("first").set_value("1");
    if (options.last) sparklineGroup.append_attribute("last").set_value("1");
    if (options.negative) sparklineGroup.append_attribute("negative").set_value("1");
    if (options.displayXAxis) sparklineGroup.append_attribute("displayXAxis").set_value("1");

    // Colors
    sparklineGroup.append_child("x14:colorSeries").append_attribute("rgb").set_value(options.seriesColor.c_str());
    sparklineGroup.append_child("x14:colorNegative").append_attribute("rgb").set_value(options.negativeColor.c_str());
    sparklineGroup.append_child("x14:colorAxis").append_attribute("rgb").set_value("FF000000"); // Base line color
    sparklineGroup.append_child("x14:colorMarkers").append_attribute("rgb").set_value(options.markersColor.c_str());
    sparklineGroup.append_child("x14:colorFirst").append_attribute("rgb").set_value(options.firstMarkerColor.c_str());
    sparklineGroup.append_child("x14:colorLast").append_attribute("rgb").set_value(options.lastMarkerColor.c_str());
    sparklineGroup.append_child("x14:colorHigh").append_attribute("rgb").set_value(options.highMarkerColor.c_str());
    sparklineGroup.append_child("x14:colorLow").append_attribute("rgb").set_value(options.lowMarkerColor.c_str());

    XLSparkline sparkline(sparklineGroup);
    sparkline.setType(options.type);
    sparkline.setLocation(location);

    // Format the data range to include the sheet name (e.g. "Sheet1!A1:B2") if it doesn't already have one
    std::string formattedRange = dataRange;
    if (formattedRange.find('!') == std::string::npos) {
        std::string sName = name();
        // Quote sheet name if it contains spaces
        if (sName.find(' ') != std::string::npos) { formattedRange = "'" + sName + "'!" + dataRange; }
        else {
            formattedRange = sName + "!" + dataRange;
        }
    }
    sparkline.setDataRange(formattedRange);
}

XLStreamReader XLWorksheet::streamReader(const XLStreamReadOptions& options) const { return XLStreamReader(this, options); }

XLStreamWriter XLWorksheet::streamWriter(bool useSharedStrings, size_t maxUniqueStrings)
{
    XLStreamWriteOptions opts;
    opts.useSharedStrings = useSharedStrings;
    opts.maxUniqueStrings = maxUniqueStrings;
    return streamWriter(opts);
}

XLStreamWriter XLWorksheet::streamWriter(const XLStreamWriteOptions& options)
{
    if (m_xmlData->m_streamWriterOpen) {
        throw XLInputError("XLWorksheet::streamWriter: a stream writer is already active on this worksheet; call close() first");
    }

    // Drop any previous stream materialization for this sheet.
    if (m_xmlData->m_isStreamed) {
        if (!m_xmlData->m_streamFilePath.empty()) {
            std::error_code ec;
            if (std::filesystem::exists(m_xmlData->m_streamFilePath, ec)) { std::filesystem::remove(m_xmlData->m_streamFilePath, ec); }
        }
        m_xmlData->m_streamFilePath.clear();
        m_xmlData->m_streamMemory.clear();
        m_xmlData->m_isStreamed    = false;
        m_xmlData->m_streamLastRow = 0;
        m_xmlData->m_streamMaxCol  = 0;
    }

    const uint32_t existingRows = rowCount();
    const bool     useFresh =
        (options.openMode == XLStreamOpenMode::Fresh) ||
        (options.openMode == XLStreamOpenMode::Auto && existingRows == 0);

    XLStreamWriter writer(this, options);

    if (useFresh) {
        // Lightweight skeleton — no full DOM serialization (export-friendly).
        writer.m_preContent =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""
            " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\""
            " xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\""
            " mc:Ignorable=\"x14ac xr xr2 xr3\""
            " xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\""
            " xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\""
            " xmlns:xr2=\"http://schemas.microsoft.com/office/spreadsheetml/2015/revision2\""
            " xmlns:xr3=\"http://schemas.microsoft.com/office/spreadsheetml/2016/revision3\">"
            "<dimension ref=\"A1:XFD1048576\"/>"
            "<sheetFormatPr baseColWidth=\"10\" defaultRowHeight=\"16\"/>";
        writer.m_bottomHalf =
            "</sheetData>"
            "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>"
            "</worksheet>";
        writer.m_preHasOpenSheetData = false;
        writer.m_baseLastRow         = 0;
        writer.m_baseMaxCol          = 0;
        writer.m_currentRow          = 1;
    }
    else {
        // Hybrid: serialize current DOM and append new rows inside sheetData.
        XMLDocument& doc       = xmlDocument();
        XMLNode      root      = doc.document_element();
        XMLNode      sheetData = root.child("sheetData");
        if (sheetData.empty()) { sheetData = ensureChild(root, "sheetData", m_nodeOrder); }

        struct StringWriter : pugi::xml_writer
        {
            std::string result;
            void        write(const void* data, size_t size) override { result.append(static_cast<const char*>(data), size); }
        } sw;

        doc.save(sw, "", pugi::format_raw | pugi::format_no_declaration);
        std::string xmlStr = sw.result;

        std::string topHalf;
        std::string bottomHalf;
        size_t      pos = xmlStr.find("<sheetData/>");
        if (pos != std::string::npos) {
            topHalf    = xmlStr.substr(0, pos) + "<sheetData>";
            bottomHalf = "</sheetData>" + xmlStr.substr(pos + 12);
        }
        else {
            pos = xmlStr.find("</sheetData>");
            if (pos != std::string::npos) {
                topHalf    = xmlStr.substr(0, pos);
                bottomHalf = xmlStr.substr(pos);
            }
            else {
                pos = xmlStr.find("<sheetData></sheetData>");
                if (pos != std::string::npos) {
                    topHalf    = xmlStr.substr(0, pos) + "<sheetData>";
                    bottomHalf = "</sheetData>" + xmlStr.substr(pos + 23);
                }
                else {
                    size_t endTag = xmlStr.find("</worksheet>");
                    topHalf       = xmlStr.substr(0, endTag) + "<sheetData>";
                    bottomHalf    = "</sheetData></worksheet>";
                }
            }
        }

        const std::string xmlDecl = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
        const size_t      headerBytes = xmlDecl.size() + topHalf.size();
        const size_t      hybridSpill = options.hybridHeaderSpillThreshold;

        writer.m_bottomHalf          = std::move(bottomHalf);
        writer.m_preHasOpenSheetData = true;

        // P1: large hybrid headers stay on disk until first row / Phase-0 inject (reduces dual-string peak).
        if (hybridSpill > 0 && headerBytes >= hybridSpill) {
            const auto base = options.tempDir.empty() ? std::filesystem::temp_directory_path() : options.tempDir;
            std::mt19937 rng(std::random_device {}());
            writer.m_preHeaderPath =
                base / (std::string("openxlsx_hybrid_hdr_") +
                        std::to_string(std::chrono::system_clock::now().time_since_epoch().count()) + "_" +
                        std::to_string(rng()) + ".xml");
            std::ofstream out(writer.m_preHeaderPath, std::ios::binary);
            if (out) {
                out.write(xmlDecl.data(), static_cast<std::streamsize>(xmlDecl.size()));
                out.write(topHalf.data(), static_cast<std::streamsize>(topHalf.size()));
                if (out.good()) {
                    writer.m_preHeaderFileBacked = true;
                    writer.m_preContent.clear();
                }
                else {
                    writer.m_preHeaderPath.clear();
                    writer.m_preContent = xmlDecl + topHalf;
                }
            }
            else {
                writer.m_preContent = xmlDecl + topHalf;
            }
        }
        else {
            writer.m_preContent = xmlDecl + topHalf;
        }
    }

    // Mark as streamed early so save paths treat the sheet correctly; path/memory filled on close.
    m_xmlData->m_isStreamed = true;

    return writer;
}

std::string XLWorksheet::registerStreamHyperlinks(const std::vector<XLStreamHyperlink>& links)
{
    if (links.empty()) return {};
    std::string xml = "<hyperlinks>";
    for (const auto& h : links) {
        xml += "<hyperlink ref=\"";
        appendEscaped(xml, h.cellRef);
        xml += '"';
        if (h.external) {
            const auto rel = relationships().addRelationship(XLRelationshipType::Hyperlink, h.target, true);
            xml += " r:id=\"";
            xml += rel.id();
            xml += '"';
        }
        else {
            xml += " location=\"";
            appendEscaped(xml, h.target);
            xml += '"';
            if (!h.display.empty()) {
                xml += " display=\"";
                appendEscaped(xml, h.display);
                xml += '"';
            }
        }
        if (!h.tooltip.empty()) {
            xml += " tooltip=\"";
            appendEscaped(xml, h.tooltip);
            xml += '"';
        }
        xml += "/>";
    }
    xml += "</hyperlinks>";
    return xml;
}

std::string XLWorksheet::registerStreamTable(const XLStreamTableOptions& table)
{
    const auto colon = table.range.find(':');
    if (colon == std::string::npos) throw XLInputError("XLStreamWriter::addTable: range must be like A1:D10");

    XLCellReference topLeft(table.range.substr(0, colon));
    XLCellReference bottomRight(table.range.substr(colon + 1));
    const uint16_t  cMin = std::min(topLeft.column(), bottomRight.column());
    const uint16_t  cMax = std::max(topLeft.column(), bottomRight.column());
    const uint16_t  colCount = static_cast<uint16_t>(cMax - cMin + 1);

    const uint32_t  tableId        = partFactory().nextTableId();
    const std::string tablesFilename = "xl/tables/table" + std::to_string(tableId) + ".xml";
    const std::string tablesRelativePath = getPathARelativeToPathB(tablesFilename, getXmlPath());

    std::string tableXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                           "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"";
    tableXml += std::to_string(tableId);
    tableXml += "\" name=\"";
    appendEscaped(tableXml, table.name);
    tableXml += "\" displayName=\"";
    appendEscaped(tableXml, table.name);
    tableXml += "\" ref=\"";
    tableXml += table.range;
    tableXml += "\" totalsRowShown=\"0\"><autoFilter ref=\"";
    tableXml += table.range;
    tableXml += "\"/><tableColumns count=\"";
    tableXml += std::to_string(colCount);
    tableXml += "\">";
    for (uint16_t i = 0; i < colCount; ++i) {
        std::string header =
            (i < table.headers.size() && !table.headers[i].empty()) ? table.headers[i] : ("Column" + std::to_string(i + 1));
        tableXml += "<tableColumn id=\"";
        tableXml += std::to_string(i + 1);
        tableXml += "\" name=\"";
        appendEscaped(tableXml, header);
        tableXml += "\"/>";
    }
    tableXml += "</tableColumns><tableStyleInfo name=\"";
    appendEscaped(tableXml, table.styleName);
    tableXml += "\" showFirstColumn=\"";
    tableXml += table.showFirstColumn ? "1" : "0";
    tableXml += "\" showLastColumn=\"";
    tableXml += table.showLastColumn ? "1" : "0";
    tableXml += "\" showRowStripes=\"";
    tableXml += table.showRowStripes ? "1" : "0";
    tableXml += "\" showColumnStripes=\"";
    tableXml += table.showColumnStripes ? "1" : "0";
    tableXml += "\"/></table>";

    XLPackageServices& pkg = package();
    pkg.archive().addEntry(tablesFilename, tableXml);
    pkg.contentTypes().addOverride("/" + tablesFilename, XLContentType::Table);
    pkg.emplaceXmlPart(tablesFilename, "", XLContentType::Table);

    const auto rel = relationships().addRelationship(XLRelationshipType::Table, tablesRelativePath);

    std::string parts = "<tableParts count=\"1\"><tablePart r:id=\"";
    parts += rel.id();
    parts += "\"/></tableParts>";
    return parts;
}

void XLWorksheet::autoFitColumn(uint16_t columnNumber)
{
    float maxWidth = 0.0f;
    // Iterate through all rows
    for (uint32_t r = 1; r <= rowCount(); ++r) {
        auto c = cell(r, columnNumber);
        if (c.value().type() != XLValueType::Empty) {
            std::string text = c.value().getString();
            
            // Basic estimation algorithm counting UTF-8 glyphs rather than raw bytes.
            // CJK characters (3 bytes usually) typically render wider (approx 2.0 Excel units)
            // ASCII characters render narrower (approx 1.1 Excel units for Calibri 11)
            float estimatedWidth = 0.0f;
            for (size_t i = 0; i < text.length();) {
                unsigned char byte = text[i];
                if ((byte & 0x80) == 0) {
                    // ASCII
                    estimatedWidth += 1.1f;
                    i += 1;
                } else if ((byte & 0xE0) == 0xC0) {
                    // 2-byte sequence
                    estimatedWidth += 1.5f;
                    i += 2;
                } else if ((byte & 0xF0) == 0xE0) {
                    // 3-byte sequence (Typical for CJK)
                    estimatedWidth += 2.1f;
                    i += 3;
                } else if ((byte & 0xF8) == 0xF0) {
                    // 4-byte sequence (Emojis, rare symbols)
                    estimatedWidth += 2.5f;
                    i += 4;
                } else {
                    // Invalid UTF-8, just step forward
                    estimatedWidth += 1.0f;
                    i += 1;
                }
            }
            
            if (estimatedWidth > maxWidth) { maxWidth = estimatedWidth; }
        }
    }

    // Add padding and cap width
    maxWidth += 1.5f;
    if (maxWidth > 255.0f) maxWidth = 255.0f;
    if (maxWidth < 8.43f) maxWidth = 8.43f;    // Default width

    column(columnNumber).setWidth(maxWidth);
}

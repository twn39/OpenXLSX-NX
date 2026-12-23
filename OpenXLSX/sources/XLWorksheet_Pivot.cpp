/*
 * OpenXLSX-NX - Modern High-Performance C++ Excel Library
 *
 * Original work Copyright (c) 2018-2025, Kenneth Troldal Balslev and OpenXLSX contributors
 * Modified work Copyright (c) 2026, Curry Tang and OpenXLSX-NX contributors
 *
 * Distributed under the BSD 3-Clause License.
 * See LICENSE.md in the project root or https://opensource.org/licenses/BSD-3-Clause
 */

#include "XLDocument.hpp"
#include "XLUtilities.hpp"
#include "XLWorkbook.hpp"
#include "XLWorksheet.hpp"
#include <pugixml.hpp>

#include "XLChart.hpp"
#include "XLComments.hpp"
#include "XLConditionalFormatting.hpp"
#include "XLDataValidation.hpp"
#include "XLDrawing.hpp"
#include "XLImageOptions.hpp"
#include "XLMergeCells.hpp"
#include "XLPageSetup.hpp"
#include "XLPivotTable.hpp"
#include "XLRelationships.hpp"
#include "XLSparkline.hpp"
#include "XLStreamReader.hpp"
#include "XLStreamWriter.hpp"
#include "XLTables.hpp"
#include "XLThreadedComments.hpp"
#include "XLException.hpp"
#include <algorithm>
#include <cctype>
#include <unordered_set>

using namespace OpenXLSX;

namespace {

std::string stripLeadingSlash(std::string p)
{
    if (!p.empty() && p.front() == '/') p.erase(0, 1);
    return p;
}

std::string unquoteSheetName(std::string sheet)
{
    if (sheet.size() >= 2 && sheet.front() == '\'' && sheet.back() == '\'')
        return sheet.substr(1, sheet.size() - 2);
    // Excel escapes doubled single-quotes inside quoted sheet names
    std::string out;
    out.reserve(sheet.size());
    for (size_t i = 0; i < sheet.size(); ++i) {
        if (sheet[i] == '\'' && i + 1 < sheet.size() && sheet[i + 1] == '\'') {
            out.push_back('\'');
            ++i;
        }
        else {
            out.push_back(sheet[i]);
        }
    }
    return out;
}

std::string normalizeRangeKey(std::string range)
{
    auto bang = range.find('!');
    if (bang == std::string::npos) return range;
    std::string sheet = unquoteSheetName(range.substr(0, bang));
    std::string ref   = range.substr(bang + 1);
    // drop $
    ref.erase(std::remove(ref.begin(), ref.end(), '$'), ref.end());
    return sheet + "!" + ref;
}

/** Resolve a relationship Target relative to a package part path into an absolute package path. */
std::string resolveRelTarget(std::string_view sourcePartPath, std::string target)
{
    if (target.empty()) return {};
    if (target.front() == '/') return stripLeadingSlash(std::string(target));

    std::string source(sourcePartPath);
    auto slash = source.find_last_of('/');
    std::string baseDir = (slash == std::string::npos) ? std::string() : source.substr(0, slash + 1);
    std::string combined = baseDir + target;
    std::string abs = eliminateDotAndDotDotFromPath(combined);
    return stripLeadingSlash(abs);
}

struct PivotSourceResolved {
    std::string identityKey;   ///< cache reuse key
    std::string sheet;         ///< worksheet name for header/data scan
    std::string ref;           ///< A1:D10 style (no sheet)
    std::string nameAttr;      ///< worksheetSource/@name when table or defined name
    bool        namedSource{false};
};

bool looksLikeSheetRange(std::string_view s)
{
    return s.find('!') != std::string_view::npos;
}

bool parseSheetAndRef(std::string_view formula, std::string& sheet, std::string& ref)
{
    std::string f(formula);
    if (!f.empty() && f.front() == '=') f.erase(0, 1);
    // trim
    while (!f.empty() && std::isspace(static_cast<unsigned char>(f.front()))) f.erase(0, 1);
    while (!f.empty() && std::isspace(static_cast<unsigned char>(f.back()))) f.pop_back();

    auto bang = f.find('!');
    if (bang == std::string::npos) return false;
    sheet = unquoteSheetName(f.substr(0, bang));
    ref   = f.substr(bang + 1);
    ref.erase(std::remove(ref.begin(), ref.end(), '$'), ref.end());
    return !sheet.empty() && ref.find(':') != std::string::npos;
}

PivotSourceResolved resolvePivotSource(XLWorksheet& self, const std::string& source)
{
    PivotSourceResolved out;
    auto& doc = self.parentDoc();
    auto  wb  = doc.workbook();

    if (source.empty())
        throw XLInputError("XLWorksheet::addPivotTable: sourceRange is empty");

    if (looksLikeSheetRange(source)) {
        std::string sheet, ref;
        if (!parseSheetAndRef(source, sheet, ref))
            throw XLInputError("XLWorksheet::addPivotTable: invalid source range \"" + source + "\"");
        out.sheet        = sheet;
        out.ref          = ref;
        out.namedSource  = false;
        out.identityKey  = "range:" + normalizeRangeKey(sheet + "!" + ref);
        return out;
    }

    // Excel Table name (search all worksheets)
    for (const auto& sheetName : wb.worksheetNames()) {
        XLWorksheet wks = wb.worksheet(sheetName);
        auto&       tc  = wks.tables();
        for (size_t i = 0; i < tc.count(); ++i) {
            XLTable t = tc[i];
            if (t.name() == source || t.displayName() == source) {
                out.sheet       = sheetName;
                out.ref         = t.rangeReference();
                out.nameAttr    = std::string(source);
                // Prefer canonical table name for cache identity
                out.nameAttr    = t.name();
                out.namedSource = true;
                out.identityKey = "table:" + t.name();
                if (out.ref.find(':') == std::string::npos)
                    throw XLInputError("XLWorksheet::addPivotTable: table \"" + t.name() + "\" has invalid range");
                return out;
            }
        }
    }

    // Defined name
    if (wb.definedNames().exists(source)) {
        auto dn = wb.definedNames().get(source);
        std::string sheet, ref;
        if (!parseSheetAndRef(dn.refersTo(), sheet, ref))
            throw XLInputError("XLWorksheet::addPivotTable: defined name \"" + source +
                               "\" does not resolve to a worksheet range");
        out.sheet       = sheet;
        out.ref         = ref;
        out.nameAttr    = std::string(source);
        out.namedSource = true;
        out.identityKey = "name:" + std::string(source);
        return out;
    }

    throw XLInputError(
        "XLWorksheet::addPivotTable: source \"" + source +
        "\" is not a Sheet!A1:B2 range, Excel Table name, or defined name");
}

std::string relsPathForPart(std::string_view partPath)
{
    std::string p = stripLeadingSlash(std::string(partPath));
    auto        slash = p.find_last_of('/');
    if (slash == std::string::npos) return "_rels/" + p + ".rels";
    return p.substr(0, slash) + "/_rels/" + p.substr(slash + 1) + ".rels";
}

std::string cachePathFromPivotTable(XLDocument& doc, const XLPivotTable& pt)
{
    const std::string ptPath = pt.getXmlPath();
    // Prefer workbook pivotCaches by cacheId (stable)
    try {
        return pt.cacheDefinition().getXmlPath();
    }
    catch (...) {
    }

    // Fallback: pivot table relationships (xmlRelationships may create empty .rels if missing).
    auto ptRels = doc.xmlRelationships(ptPath);
    for (const auto& rel : ptRels.relationships()) {
        if (rel.type() == XLRelationshipType::PivotCacheDefinition) {
            return resolveRelTarget(ptPath, rel.target());
        }
    }
    return {};
}

int countPivotsUsingCache(XLDocument& doc, const std::string& cachePath)
{
    const std::string want = stripLeadingSlash(cachePath);
    int               n    = 0;
    // Use relationship-first public discovery on each worksheet (matches ECMA-376).
    for (const auto& sheetName : doc.workbook().worksheetNames()) {
        XLWorksheet wks = doc.workbook().worksheet(sheetName);
        for (auto& pt : wks.pivotTables()) {
            try {
                if (stripLeadingSlash(pt.cacheDefinition().getXmlPath()) == want) ++n;
            }
            catch (...) {
            }
        }
    }
    return n;
}

void removeWorksheetPivotIndexEntry(XLWorksheet& wks, std::string_view rId)
{
    XMLNode ptNode = wks.xmlDocument().document_element().child("pivotTables");
    if (ptNode.empty()) return;
    for (auto pt = ptNode.child("pivotTable"); pt;) {
        auto next = pt.next_sibling("pivotTable");
        if (std::string(pt.attribute("r:id").value()) == rId) {
            ptNode.remove_child(pt);
        }
        pt = next;
    }
    if (ptNode.first_child().empty()) {
        wks.xmlDocument().document_element().remove_child(ptNode);
    }
}

void deleteOrphanPivotCache(XLDocument& doc, const std::string& cachePath, uint32_t cacheId)
{
    if (cachePath.empty()) return;

    // Remove workbook pivotCaches entry + relationship
    auto      wb      = doc.workbook();
    XMLNode   wbRoot  = wb.xmlDocument().document_element();
    XMLNode   caches  = wbRoot.child("pivotCaches");
    std::string rId;
    if (!caches.empty()) {
        for (auto pc = caches.child("pivotCache"); pc;) {
            auto next = pc.next_sibling("pivotCache");
            if (pc.attribute("cacheId").as_uint() == cacheId) {
                rId = pc.attribute("r:id").value();
                caches.remove_child(pc);
            }
            pc = next;
        }
        // Prefer element-count: leftover whitespace text nodes must not keep an empty pivotCaches.
        if (caches.child("pivotCache").empty()) wbRoot.remove_child(caches);
    }
    if (!rId.empty()) {
        try {
            doc.workbookRelationships().deleteRelationship(rId);
        }
        catch (...) {
        }
    }

    // Delete cache records if linked (only when a .rels part already exists).
    const std::string cacheRels = relsPathForPart(cachePath);
    if (doc.archive().hasEntry(cacheRels)) {
        auto crels = doc.xmlRelationships(cachePath);
        for (const auto& rel : crels.relationships()) {
            if (rel.type() == XLRelationshipType::PivotCacheRecords) {
                doc.deleteManagedXmlPart(resolveRelTarget(cachePath, rel.target()));
            }
        }
    }
    doc.deleteManagedXmlPart(cachePath);
}

struct PivotFieldRequirements
{
    std::unordered_set<std::string> axisFieldNames;
    std::unordered_set<std::string> deepSharedFields;
};

PivotFieldRequirements validatePivotOptions(const XLPivotTableOptions& options)
{
    if (options.name().size() > 255)
        throw XLInputError("XLWorksheet::addPivotTable: pivot table name exceeds 255 characters");
    if (options.targetCell().empty())
        throw XLInputError("XLWorksheet::addPivotTable: targetCell is empty");

    PivotFieldRequirements reqs;
    auto checkAxis = [&](const std::vector<XLPivotField>& fields, const char* axis) {
        for (const auto& f : fields) {
            if (f.name.empty())
                throw XLInputError(std::string("XLWorksheet::addPivotTable: empty field name on ") + axis);
            if (!reqs.axisFieldNames.insert(f.name).second)
                throw XLInputError("XLWorksheet::addPivotTable: field \"" + f.name +
                                   "\" cannot appear in more than one of rows/columns/filters");
        }
    };
    checkAxis(options.rows(), "rows");
    checkAxis(options.columns(), "columns");
    checkAxis(options.filters(), "filters");

    for (const auto& f : options.filters()) reqs.deepSharedFields.insert(f.name);
    for (const auto& f : options.rows())
        if (!f.selectedItems.empty()) reqs.deepSharedFields.insert(f.name);
    for (const auto& f : options.columns())
        if (!f.selectedItems.empty()) reqs.deepSharedFields.insert(f.name);
    for (const auto& f : options.data()) {
        const auto t = f.showValuesAs.type;
        if (t == XLPivotShowValuesAs::Normal) continue;
        if (pivotShowValuesAsNeedsBaseField(t)) {
            if (f.showValuesAs.baseField.empty())
                throw XLInputError("XLWorksheet::addPivotTable: ShowValuesAs requires baseField for field \"" +
                                   f.name + "\"");
            reqs.deepSharedFields.insert(f.showValuesAs.baseField);
        }
        if (pivotShowValuesAsNeedsBaseItem(t) && f.showValuesAs.baseItem.empty())
            throw XLInputError("XLWorksheet::addPivotTable: ShowValuesAs requires baseItem for field \"" + f.name +
                               "\"");
    }
    return reqs;
}

struct PivotCacheBinding
{
    uint32_t               cacheId{0};
    XLPivotCacheDefinition cacheDef{nullptr};
    bool                   isNewCache{true};
};

PivotCacheBinding findOrCreatePivotCache(XLDocument& doc, XLWorkbook& wb, const PivotSourceResolved& src)
{
    PivotCacheBinding binding;
    XMLNode           wbNode          = wb.xmlDocument().document_element();
    XMLNode           pivotCachesNode = wbNode.child("pivotCaches");

    if (!pivotCachesNode.empty()) {
        for (auto cache : pivotCachesNode.children("pivotCache")) {
            std::string rId = cache.attribute("r:id").value();
            if (rId.empty()) continue;
            std::string targetPath = doc.workbookRelationships().relationshipById(rId).target();
            if (!targetPath.empty() && targetPath[0] != '/') targetPath = "/xl/" + targetPath;
            targetPath = stripLeadingSlash(eliminateDotAndDotDotFromPath(targetPath));

            XLXmlData* xmlData = doc.findXmlPart(targetPath, true);
            if (xmlData == nullptr) continue;
            XLPivotCacheDefinition existingCache(xmlData);
            XMLNode                wsSrc = existingCache.xmlDocument().document_element().child("cacheSource").child("worksheetSource");
            if (wsSrc.empty()) continue;

            std::string nameAttr = wsSrc.attribute("name").value();
            if (!nameAttr.empty()) {
                if (src.identityKey == "table:" + nameAttr || src.identityKey == "name:" + nameAttr ||
                    src.nameAttr == nameAttr) {
                    binding.cacheId    = cache.attribute("cacheId").as_uint();
                    binding.cacheDef   = existingCache;
                    binding.isNewCache = false;
                    return binding;
                }
            }
            else {
                std::string sheet       = wsSrc.attribute("sheet").value();
                std::string ref         = wsSrc.attribute("ref").value();
                std::string existingKey = "range:" + normalizeRangeKey(sheet + "!" + ref);
                if (existingKey == src.identityKey) {
                    binding.cacheId    = cache.attribute("cacheId").as_uint();
                    binding.cacheDef   = existingCache;
                    binding.isNewCache = false;
                    return binding;
                }
            }
        }
    }

    binding.cacheDef = doc.createPivotCacheDefinition();

    std::string cacheDefRelPath = getPathARelativeToPathB(binding.cacheDef.getXmlPath(), wb.getXmlPath());
    auto        cacheRel        = doc.workbookRelationships().addRelationship(XLRelationshipType::PivotCacheDefinition, cacheDefRelPath);

    if (pivotCachesNode.empty()) {
        pivotCachesNode = wbNode.insert_child_before("pivotCaches", wbNode.child("extLst"));
        if (pivotCachesNode.empty()) pivotCachesNode = wbNode.append_child("pivotCaches");
    }

    uint32_t nextId = 1;
    for (auto cache : pivotCachesNode.children("pivotCache")) {
        uint32_t id = cache.attribute("cacheId").as_uint();
        if (id >= nextId) nextId = id + 1;
    }

    XMLNode pcNode = pivotCachesNode.append_child("pivotCache");
    pcNode.append_attribute("cacheId").set_value(nextId);
    pcNode.append_attribute("r:id").set_value(cacheRel.id().c_str());

    binding.cacheId    = nextId;
    binding.isNewCache = true;
    return binding;
}

struct PivotCacheData
{
    std::vector<std::string>              headers;
    std::vector<std::vector<std::string>> sharedItemStrings;
};

void configurePivotTableRoot(XMLNode ptRoot, const XLPivotTableOptions& options, uint32_t cacheId)
{
    ptRoot.attribute("name").set_value(options.name().empty() ? "PivotTable1" : options.name().c_str());
    ptRoot.attribute("cacheId").set_value(cacheId);

    setAttrBool01(ptRoot, "rowGrandTotals", options.rowGrandTotals());
    setAttrBool01(ptRoot, "colGrandTotals", options.colGrandTotals());
    setAttrBool01(ptRoot, "showDrill", options.showDrill());
    setAttrBool01(ptRoot, "useAutoFormatting", options.useAutoFormatting());
    setAttrBool01(ptRoot, "pageOverThenDown", options.pageOverThenDown());
    setAttrBool01(ptRoot, "mergeItem", options.mergeItem());
    setAttrBool01(ptRoot, "compactData", options.classicLayout() ? false : options.compactData());
    setAttrBool01(ptRoot, "showError", options.showError());
    setAttrBool01(ptRoot, "gridDropZones", options.classicLayout());
    setAttrBool01(ptRoot, "fieldPrintTitles", options.fieldPrintTitles());
    setAttrBool01(ptRoot, "itemPrintTitles", options.itemPrintTitles());

    XMLNode styleInfoNode = ptRoot.child("pivotTableStyleInfo");
    if (!styleInfoNode) styleInfoNode = ptRoot.append_child("pivotTableStyleInfo");

    setAttr(styleInfoNode, "name", options.pivotTableStyleName());
    setAttrBool01(styleInfoNode, "showRowHeaders", options.showRowHeaders());
    setAttrBool01(styleInfoNode, "showColHeaders", options.showColHeaders());
    setAttrBool01(styleInfoNode, "showRowStripes", options.showRowStripes());
    setAttrBool01(styleInfoNode, "showColStripes", options.showColStripes());
    setAttrBool01(styleInfoNode, "showLastColumn", options.showLastColumn());
}

void writeCacheWorksheetSource(XMLNode cacheDefRoot, const PivotSourceResolved& src)
{
    XMLNode sourceNode = cacheDefRoot.child("cacheSource").child("worksheetSource");
    if (src.namedSource) {
        setAttr(sourceNode, "name", src.nameAttr);
    }
    else if (sourceNode.attribute("name")) {
        sourceNode.remove_attribute("name");
    }
    setAttr(sourceNode, "ref", src.ref);
    if (!src.sheet.empty()) setAttr(sourceNode, "sheet", src.sheet);
}

std::string formatCacheNumber(double v)
{
    if (v == std::floor(v) && std::abs(v) < 1e15) return std::to_string(static_cast<int64_t>(v));
    return fmt::format("{}", v);
}

PivotCacheData populateNewPivotCache(XLWorkbook&                   wb,
                                     XMLNode                       cacheDefRoot,
                                     const PivotSourceResolved&    src,
                                     const PivotFieldRequirements& reqs)
{
    writeCacheWorksheetSource(cacheDefRoot, src);

    if (src.sheet.empty() || src.ref.find(':') == std::string::npos) {
        throw XLInputError("XLWorksheet::addPivotTable: resolved source range is invalid");
    }
    XLWorksheet     srcWks = wb.worksheet(src.sheet);
    XLCellReference startRef(src.ref.substr(0, src.ref.find(':')));
    XLCellReference endRef(src.ref.substr(src.ref.find(':') + 1));
    if (endRef.row() < startRef.row() || endRef.column() < startRef.column()) {
        throw XLInputError("XLWorksheet::addPivotTable: source range is inverted or empty");
    }

    PivotCacheData data;
    for (uint16_t col = startRef.column(); col <= endRef.column(); ++col) {
        XLCellValue val = srcWks.cell(startRef.row(), col).value();
        std::string headerName;
        if (val.type() == XLValueType::String) headerName = val.get<std::string>();
        else if (val.type() == XLValueType::Empty)
            throw XLInputError("XLWorksheet::addPivotTable: header cell is empty in column " + std::to_string(col));
        else
            headerName = val.getString();
        if (headerName.empty())
            throw XLInputError("XLWorksheet::addPivotTable: empty header name in source range");
        data.headers.push_back(std::move(headerName));
    }
    if (data.headers.empty())
        throw XLInputError("XLWorksheet::addPivotTable: source has no header columns");

    std::vector<std::vector<XLCellValue>> uniqueValuesPerColumn(data.headers.size());
    data.sharedItemStrings.resize(data.headers.size());
    std::vector<bool> columnIsNumeric(data.headers.size(), false);

    size_t colIdx = 0;
    for (uint16_t col = startRef.column(); col <= endRef.column(); ++col) {
        if (colIdx >= data.headers.size()) break;
        std::vector<XLCellValue>        uniques;
        std::vector<std::string>        uniqueStrs;
        std::unordered_set<std::string> seen;
        bool                            allNumeric = true;
        bool                            anyValue   = false;
        for (uint32_t row = startRef.row() + 1; row <= endRef.row(); ++row) {
            XLCellValue val = srcWks.cell(row, col).value();
            std::string strVal;
            if (val.type() == XLValueType::Empty) {
                strVal     = "";
                allNumeric = false;
            }
            else if (val.type() == XLValueType::Boolean) {
                strVal     = val.get<bool>() ? "1" : "0";
                allNumeric = false;
                anyValue   = true;
            }
            else if (val.type() == XLValueType::Integer || val.type() == XLValueType::Float) {
                strVal   = val.getString();
                anyValue = true;
            }
            else {
                strVal     = val.getString();
                allNumeric = false;
                anyValue   = true;
            }
            if (seen.insert(strVal).second) {
                uniques.push_back(val);
                uniqueStrs.push_back(std::move(strVal));
            }
        }
        const bool isAxisField  = (reqs.axisFieldNames.count(data.headers[colIdx]) > 0);
        columnIsNumeric[colIdx] = allNumeric && anyValue && !isAxisField;
        const bool needDeep     = reqs.deepSharedFields.count(data.headers[colIdx]) > 0;
        if (needDeep) {
            uniqueValuesPerColumn[colIdx]  = std::move(uniques);
            data.sharedItemStrings[colIdx] = std::move(uniqueStrs);
        }
        else if (columnIsNumeric[colIdx]) {
            uniqueValuesPerColumn[colIdx] = std::move(uniques);
        }
        colIdx++;
    }

    XMLNode cacheFieldsNode = cacheDefRoot.child("cacheFields");
    if (cacheFieldsNode.empty()) cacheFieldsNode = cacheDefRoot.append_child("cacheFields");
    cacheFieldsNode.remove_children();
    setAttr(cacheFieldsNode, "count", data.headers.size());

    for (size_t fieldColIdx = 0; fieldColIdx < data.headers.size(); ++fieldColIdx) {
        const auto& h               = data.headers[fieldColIdx];
        XMLNode     fieldNode       = cacheFieldsNode.append_child("cacheField");
        fieldNode.append_attribute("name").set_value(h.c_str());
        fieldNode.append_attribute("numFmtId").set_value("0");

        XMLNode     sharedItemsNode = fieldNode.append_child("sharedItems");
        const auto& uniques         = uniqueValuesPerColumn[fieldColIdx];
        const bool  needDeep        = reqs.deepSharedFields.count(h) > 0;

        if (!needDeep && !columnIsNumeric[fieldColIdx]) {
            sharedItemsNode.append_attribute("containsBlank").set_value("1");
            sharedItemsNode.append_child("m");
        }
        else if (uniques.empty()) {
            sharedItemsNode.append_attribute("containsBlank").set_value("1");
            sharedItemsNode.append_attribute("count").set_value("0");
            sharedItemsNode.append_child("m");
        }
        else if (columnIsNumeric[fieldColIdx] && !needDeep) {
            double minVal = std::numeric_limits<double>::max();
            double maxVal = std::numeric_limits<double>::lowest();
            bool   allInt = true;
            for (const auto& val : uniques) {
                double d = (val.type() == XLValueType::Integer)
                               ? static_cast<double>(val.get<int64_t>())
                               : val.get<double>();
                if (val.type() != XLValueType::Integer) allInt = false;
                if (d < minVal) minVal = d;
                if (d > maxVal) maxVal = d;
            }
            sharedItemsNode.append_attribute("containsSemiMixedTypes").set_value("0");
            sharedItemsNode.append_attribute("containsString").set_value("0");
            sharedItemsNode.append_attribute("containsNumber").set_value("1");
            if (allInt) sharedItemsNode.append_attribute("containsInteger").set_value("1");
            sharedItemsNode.append_attribute("minValue").set_value(formatCacheNumber(minVal).c_str());
            sharedItemsNode.append_attribute("maxValue").set_value(formatCacheNumber(maxVal).c_str());
        }
        else {
            bool     hasBlank  = false;
            bool     hasNumber = false;
            bool     hasString = false;
            bool     allInt    = true;
            double   minVal    = std::numeric_limits<double>::max();
            double   maxVal    = std::numeric_limits<double>::lowest();
            uint32_t valCount  = 0;

            for (const auto& val : uniques) {
                if (val.type() == XLValueType::Empty) {
                    hasBlank = true;
                    sharedItemsNode.append_child("m");
                }
                else if (val.type() == XLValueType::Boolean) {
                    sharedItemsNode.append_child("b").append_attribute("v").set_value(val.get<bool>() ? "1" : "0");
                    allInt = false;
                    valCount++;
                }
                else if (val.type() == XLValueType::Integer) {
                    sharedItemsNode.append_child("n").append_attribute("v").set_value(std::to_string(val.get<int64_t>()).c_str());
                    double d = static_cast<double>(val.get<int64_t>());
                    if (d < minVal) minVal = d;
                    if (d > maxVal) maxVal = d;
                    hasNumber = true;
                    valCount++;
                }
                else if (val.type() == XLValueType::Float) {
                    sharedItemsNode.append_child("n").append_attribute("v").set_value(fmt::format("{}", val.get<double>()).c_str());
                    double d = val.get<double>();
                    if (d < minVal) minVal = d;
                    if (d > maxVal) maxVal = d;
                    hasNumber = true;
                    allInt    = false;
                    valCount++;
                }
                else {
                    sharedItemsNode.append_child("s").append_attribute("v").set_value(val.get<std::string>().c_str());
                    hasString = true;
                    allInt    = false;
                    valCount++;
                }
            }
            if (hasNumber && !hasString && !hasBlank) {
                sharedItemsNode.append_attribute("containsSemiMixedTypes").set_value("0");
                sharedItemsNode.append_attribute("containsString").set_value("0");
                sharedItemsNode.append_attribute("containsNumber").set_value("1");
                if (allInt) sharedItemsNode.append_attribute("containsInteger").set_value("1");
                sharedItemsNode.append_attribute("minValue").set_value(formatCacheNumber(minVal).c_str());
                sharedItemsNode.append_attribute("maxValue").set_value(formatCacheNumber(maxVal).c_str());
            }
            else if (hasBlank) {
                sharedItemsNode.append_attribute("containsBlank").set_value("1");
            }
            sharedItemsNode.append_attribute("count").set_value(valCount);
        }
    }

    if (cacheDefRoot.attribute("saveData")) cacheDefRoot.attribute("saveData").set_value("0");
    return data;
}

PivotCacheData readExistingPivotCache(XMLNode cacheDefRoot)
{
    PivotCacheData data;
    XMLNode        cacheFieldsNode = cacheDefRoot.child("cacheFields");
    for (auto cf : cacheFieldsNode.children("cacheField")) {
        data.headers.emplace_back(cf.attribute("name").value());

        std::vector<std::string> uniqueStrs;
        XMLNode                  sharedItemsNode = cf.child("sharedItems");
        if (!sharedItemsNode.empty()) {
            for (auto item : sharedItemsNode.children()) {
                std::string tagName = item.name();
                if (tagName == "m") {
                    uniqueStrs.emplace_back("");
                }
                else if (tagName == "b" || tagName == "n" || tagName == "s" || tagName == "d" || tagName == "e") {
                    const char* v = item.attribute("v").value();
                    if (!v || !*v) v = item.attribute("val").value();
                    uniqueStrs.emplace_back(v ? v : "");
                }
            }
        }
        data.sharedItemStrings.push_back(std::move(uniqueStrs));
    }
    return data;
}

struct PivotAxisIndices
{
    std::vector<int> rowIndices;
    std::vector<int> colIndices;
    std::vector<int> dataIndices;
    std::vector<int> filterIndices;
};

int findHeaderIndex(const std::vector<std::string>& headers, const std::string& name)
{
    auto it = std::find(headers.begin(), headers.end(), name);
    return (it != headers.end()) ? gsl::narrow_cast<int>(std::distance(headers.begin(), it)) : -1;
}

const XLPivotField* findPivotFieldByName(const std::vector<XLPivotField>& fields, const std::string& name)
{
    for (const auto& f : fields) {
        if (f.name == name) return &f;
    }
    return nullptr;
}

PivotAxisIndices resolvePivotAxisIndices(const XLPivotTableOptions& options, const PivotCacheData& data)
{
    PivotAxisIndices indices;
    auto requireFieldIndex = [&](const std::string& fieldName, const char* role) -> int {
        int idx = findHeaderIndex(data.headers, fieldName);
        if (idx < 0)
            throw XLInputError(std::string("XLWorksheet::addPivotTable: ") + role + " field \"" + fieldName +
                               "\" not found in source headers");
        return idx;
    };

    for (const auto& rf : options.rows()) indices.rowIndices.push_back(requireFieldIndex(rf.name, "row"));
    for (const auto& cf : options.columns()) indices.colIndices.push_back(requireFieldIndex(cf.name, "column"));
    for (const auto& df : options.data()) indices.dataIndices.push_back(requireFieldIndex(df.name, "data"));
    for (const auto& ff : options.filters()) indices.filterIndices.push_back(requireFieldIndex(ff.name, "filter"));

    auto validateSelected = [&](const XLPivotField& fld, int fieldIdx) {
        if (fld.selectedItems.empty() || fieldIdx < 0 ||
            static_cast<size_t>(fieldIdx) >= data.sharedItemStrings.size())
            return;
        const auto& uniques = data.sharedItemStrings[static_cast<size_t>(fieldIdx)];
        if (uniques.empty()) return;
        for (const auto& sel : fld.selectedItems) {
            if (std::find(uniques.begin(), uniques.end(), sel) == uniques.end()) {
                throw XLInputError("XLWorksheet::addPivotTable: selected item \"" + sel + "\" not found in field \"" +
                                   fld.name + "\"");
            }
        }
    };
    for (size_t k = 0; k < options.rows().size(); ++k) validateSelected(options.rows()[k], indices.rowIndices[k]);
    for (size_t k = 0; k < options.columns().size(); ++k) validateSelected(options.columns()[k], indices.colIndices[k]);
    for (size_t k = 0; k < options.filters().size(); ++k) validateSelected(options.filters()[k], indices.filterIndices[k]);

    return indices;
}

void buildPivotFieldsXml(XMLNode                    pivotFieldsNode,
                         const XLPivotTableOptions& options,
                         const PivotCacheData&      data,
                         const PivotAxisIndices&    indices)
{
    pivotFieldsNode.remove_children();
    pivotFieldsNode.attribute("count").set_value(data.headers.size());

    auto buildItemsNode = [&](XMLNode ptFieldNode, int fieldIdx, const std::vector<std::string>& selectedItems) {
        XMLNode itemsNode = ptFieldNode.append_child("items");
        if (selectedItems.empty() || fieldIdx >= static_cast<int>(data.sharedItemStrings.size())) {
            itemsNode.append_attribute("count").set_value("1");
            itemsNode.append_child("item").append_attribute("t").set_value("default");
            return;
        }
        const auto& uniques   = data.sharedItemStrings[static_cast<size_t>(fieldIdx)];
        uint32_t    itemCount = 0;
        for (size_t x = 0; x < uniques.size(); ++x) {
            bool    isSelected = std::find(selectedItems.begin(), selectedItems.end(), uniques[x]) != selectedItems.end();
            XMLNode itemNode   = itemsNode.append_child("item");
            itemNode.append_attribute("x").set_value(x);
            if (!isSelected) itemNode.append_attribute("h").set_value("1");
            itemCount++;
        }
        itemsNode.append_child("item").append_attribute("t").set_value("default");
        itemsNode.append_attribute("count").set_value(itemCount + 1);
    };

    auto applyAxisLayout = [&](XMLNode ptFieldNode, const XLPivotField* fld) {
        const bool classic = options.classicLayout();
        const bool compact = classic ? false : (fld ? fld->compact : false);
        const bool outline = classic ? false : (fld ? fld->outline : false);
        const bool showAll = fld ? fld->showAll : false;
        ptFieldNode.append_attribute("compact").set_value(compact ? "1" : "0");
        ptFieldNode.append_attribute("outline").set_value(outline ? "1" : "0");
        ptFieldNode.append_attribute("showAll").set_value(showAll ? "1" : "0");
        if (fld && fld->insertBlankRow) ptFieldNode.append_attribute("insertBlankRow").set_value("1");
        if (fld && !fld->defaultSubtotal) ptFieldNode.append_attribute("defaultSubtotal").set_value("0");
        if (fld && !fld->customName.empty()) ptFieldNode.append_attribute("name").set_value(fld->customName.c_str());
    };

    int i = 0;
    for (const auto& h : data.headers) {
        XMLNode ptFieldNode = pivotFieldsNode.append_child("pivotField");

        const bool isRow    = std::find(indices.rowIndices.begin(), indices.rowIndices.end(), i) != indices.rowIndices.end();
        const bool isCol    = std::find(indices.colIndices.begin(), indices.colIndices.end(), i) != indices.colIndices.end();
        const bool isData   = std::find(indices.dataIndices.begin(), indices.dataIndices.end(), i) != indices.dataIndices.end();
        const bool isFilter = std::find(indices.filterIndices.begin(), indices.filterIndices.end(), i) != indices.filterIndices.end();

        if (isRow) {
            ptFieldNode.append_attribute("axis").set_value("axisRow");
            const XLPivotField* rf = findPivotFieldByName(options.rows(), h);
            applyAxisLayout(ptFieldNode, rf);
            buildItemsNode(ptFieldNode, i, rf ? rf->selectedItems : std::vector<std::string>{});
        }
        else if (isCol) {
            ptFieldNode.append_attribute("axis").set_value("axisCol");
            const XLPivotField* cf = findPivotFieldByName(options.columns(), h);
            applyAxisLayout(ptFieldNode, cf);
            buildItemsNode(ptFieldNode, i, cf ? cf->selectedItems : std::vector<std::string>{});
        }
        else if (isFilter) {
            ptFieldNode.append_attribute("axis").set_value("axisPage");
            applyAxisLayout(ptFieldNode, findPivotFieldByName(options.filters(), h));
            size_t   memberCount = (static_cast<size_t>(i) < data.sharedItemStrings.size()) ? data.sharedItemStrings[i].size() : 0;
            XMLNode  itemsNode   = ptFieldNode.append_child("items");
            itemsNode.append_attribute("count").set_value(static_cast<uint32_t>(memberCount) + 1);
            for (size_t xi = 0; xi < memberCount; ++xi) {
                itemsNode.append_child("item").append_attribute("x").set_value(static_cast<uint32_t>(xi));
            }
            itemsNode.append_child("item").append_attribute("t").set_value("default");
        }
        else if (isData) {
            ptFieldNode.append_attribute("dataField").set_value("1");
            ptFieldNode.append_attribute("showAll").set_value("0");
            if (options.classicLayout()) {
                ptFieldNode.append_attribute("compact").set_value("0");
                ptFieldNode.append_attribute("outline").set_value("0");
            }
        }
        else {
            ptFieldNode.append_attribute("showAll").set_value("0");
            if (options.classicLayout()) {
                ptFieldNode.append_attribute("compact").set_value("0");
                ptFieldNode.append_attribute("outline").set_value("0");
            }
        }
        i++;
    }
}

void buildPivotDataFieldsXml(XMLNode ptRoot, const XLPivotTableOptions& options, const PivotCacheData& data)
{
    XMLNode dataFieldsNode = ptRoot.insert_child_before("dataFields", ptRoot.child("pivotTableStyleInfo"));
    dataFieldsNode.append_attribute("count").set_value(options.data().size());

    for (const auto& dataFld : options.data()) {
        int idx = findHeaderIndex(data.headers, dataFld.name);
        if (idx < 0) continue;

        XMLNode     dfield  = dataFieldsNode.append_child("dataField");
        const char* subType = pivotSubtotalToString(dataFld.subtotal);
        std::string prefix  = "Sum of ";
        switch (dataFld.subtotal) {
            case XLPivotSubtotal::Average: prefix = "Average of "; break;
            case XLPivotSubtotal::Count: prefix = "Count of "; break;
            case XLPivotSubtotal::Max: prefix = "Max of "; break;
            case XLPivotSubtotal::Min: prefix = "Min of "; break;
            case XLPivotSubtotal::Product: prefix = "Product of "; break;
            case XLPivotSubtotal::CountNums: prefix = "Count Nums of "; break;
            case XLPivotSubtotal::StdDev: prefix = "StdDev of "; break;
            case XLPivotSubtotal::StdDevP: prefix = "StdDevP of "; break;
            case XLPivotSubtotal::Var: prefix = "Var of "; break;
            case XLPivotSubtotal::VarP: prefix = "VarP of "; break;
            default: prefix = "Sum of "; break;
        }

        std::string dName = dataFld.customName.empty() ? (prefix + dataFld.name) : dataFld.customName;
        dfield.append_attribute("name").set_value(dName.c_str());
        dfield.append_attribute("fld").set_value(idx);
        if (dataFld.subtotal != XLPivotSubtotal::Sum) dfield.append_attribute("subtotal").set_value(subType);

        const auto sva          = dataFld.showValuesAs;
        int        baseFieldIdx = 0;
        int        baseItemIdx  = 0;
        if (sva.type != XLPivotShowValuesAs::Normal) {
            if (pivotShowValuesAsNeedsBaseField(sva.type)) {
                baseFieldIdx = findHeaderIndex(data.headers, sva.baseField);
                if (baseFieldIdx < 0)
                    throw XLInputError("XLWorksheet::addPivotTable: ShowValuesAs baseField \"" + sva.baseField +
                                       "\" not found");
            }
            if (pivotShowValuesAsNeedsBaseItem(sva.type)) {
                if (baseFieldIdx < 0 || static_cast<size_t>(baseFieldIdx) >= data.sharedItemStrings.size())
                    throw XLInputError("XLWorksheet::addPivotTable: ShowValuesAs baseItem requires shared items");
                const auto& labels = data.sharedItemStrings[static_cast<size_t>(baseFieldIdx)];
                auto        it     = std::find(labels.begin(), labels.end(), sva.baseItem);
                if (it == labels.end())
                    throw XLInputError("XLWorksheet::addPivotTable: ShowValuesAs baseItem \"" + sva.baseItem +
                                       "\" not found in field \"" + sva.baseField + "\"");
                baseItemIdx = static_cast<int>(std::distance(labels.begin(), it));
            }

            const char* showStr = pivotShowValuesAsToString(sva.type);
            if (pivotShowValuesAsNeedsX14(sva.type)) {
                XMLNode extLst = dfield.append_child("extLst");
                XMLNode ext    = extLst.append_child("ext");
                ext.append_attribute("uri").set_value("{E15A36E0-9728-4e99-A89B-3F7291B0FE68}");
                ext.append_attribute("xmlns:x14")
                    .set_value("http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
                ext.append_child("x14:dataField").append_attribute("pivotShowAs").set_value(showStr);
            }
            else {
                dfield.append_attribute("showDataAs").set_value(showStr);
            }
            dfield.append_attribute("baseField").set_value(baseFieldIdx);
            dfield.append_attribute("baseItem").set_value(baseItemIdx);
        }
        else {
            dfield.append_attribute("baseField").set_value("0");
            dfield.append_attribute("baseItem").set_value("0");
        }

        if (dataFld.numFmtId != 0) dfield.append_attribute("numFmtId").set_value(dataFld.numFmtId);
    }
}

void buildPivotAxisAndDataXml(XMLNode                    ptRoot,
                              XMLNode                    pivotFieldsNode,
                              const XLPivotTableOptions& options,
                              const PivotCacheData&      data,
                              const PivotAxisIndices&    indices)
{
    for (const char* tag : {"rowFields", "rowItems", "colFields", "colItems", "pageFields", "dataFields"}) {
        if (XMLNode existing = ptRoot.child(tag); !existing.empty()) ptRoot.remove_child(existing);
    }
    std::vector<XMLNode> strayWs;
    for (auto node = ptRoot.first_child(); node; node = node.next_sibling()) {
        if (node.type() == pugi::node_pcdata || node.type() == pugi::node_cdata) {
            std::string_view txt = node.value();
            if (std::all_of(txt.begin(), txt.end(), [](unsigned char c) { return std::isspace(c) != 0; }))
                strayWs.push_back(node);
        }
    }
    for (auto& n : strayWs) ptRoot.remove_child(n);

    const bool hasVirtualDataField = (options.data().size() > 1);
    const bool virtualDataOnRows   = options.dataOnRows();

    XMLNode rowFieldsNode;
    XMLNode rowItemsNode;
    if (!indices.rowIndices.empty() || (hasVirtualDataField && virtualDataOnRows)) {
        rowFieldsNode = ptRoot.insert_child_after("rowFields", pivotFieldsNode);
        rowFieldsNode.append_attribute("count").set_value(indices.rowIndices.size() +
                                                          (hasVirtualDataField && virtualDataOnRows ? 1 : 0));
        for (int idx : indices.rowIndices) rowFieldsNode.append_child("field").append_attribute("x").set_value(idx);
        if (hasVirtualDataField && virtualDataOnRows)
            rowFieldsNode.append_child("field").append_attribute("x").set_value("-2");

        rowItemsNode        = ptRoot.insert_child_after("rowItems", rowFieldsNode);
        uint32_t rItemCount = 0;
        for (int idx : indices.rowIndices) {
            size_t memberCount = (static_cast<size_t>(idx) < data.sharedItemStrings.size())
                                     ? data.sharedItemStrings[idx].size() : 1;
            const XLPivotField* rf = findPivotFieldByName(options.rows(), data.headers[idx]);
            rItemCount += static_cast<uint32_t>((rf && !rf->selectedItems.empty()) ? rf->selectedItems.size() : memberCount);
        }
        if (options.rowGrandTotals()) rItemCount += (hasVirtualDataField && virtualDataOnRows ? indices.dataIndices.size() : 1);
        if (rItemCount == 0) rItemCount = 1;
        rowItemsNode.append_attribute("count").set_value(rItemCount);

        uint32_t rowDataItems = rItemCount - (options.rowGrandTotals() ? 1 : 0);
        for (uint32_t ri = 0; ri < rowDataItems; ++ri) rowItemsNode.append_child("i").append_child("x");
        if (options.rowGrandTotals()) {
            XMLNode grandRow = rowItemsNode.append_child("i");
            grandRow.append_attribute("t").set_value("grand");
            grandRow.append_child("x");
        }
    }

    XMLNode colItemsNode;
    if (!indices.colIndices.empty() || (hasVirtualDataField && !virtualDataOnRows)) {
        XMLNode insertAfter   = rowItemsNode.empty() ? (rowFieldsNode.empty() ? pivotFieldsNode : rowFieldsNode) : rowItemsNode;
        XMLNode colFieldsNode = ptRoot.insert_child_after("colFields", insertAfter);
        colFieldsNode.append_attribute("count").set_value(indices.colIndices.size() +
                                                          (hasVirtualDataField && !virtualDataOnRows ? 1 : 0));
        for (int idx : indices.colIndices) colFieldsNode.append_child("field").append_attribute("x").set_value(idx);
        if (hasVirtualDataField && !virtualDataOnRows)
            colFieldsNode.append_child("field").append_attribute("x").set_value("-2");

        colItemsNode = ptRoot.insert_child_after("colItems", colFieldsNode);
        uint32_t localColMultiplier = (hasVirtualDataField && !virtualDataOnRows)
                                          ? static_cast<uint32_t>(indices.dataIndices.size()) : 1;
        uint32_t localColItemsCount = 0;
        for (int idx : indices.colIndices) {
            const XLPivotField* cf = findPivotFieldByName(options.columns(), data.headers[idx]);
            if (cf && !cf->selectedItems.empty()) localColItemsCount += static_cast<uint32_t>(cf->selectedItems.size());
            else if (static_cast<size_t>(idx) < data.sharedItemStrings.size())
                localColItemsCount += static_cast<uint32_t>(data.sharedItemStrings[idx].size());
        }
        if (localColItemsCount == 0) localColItemsCount = 1;

        uint32_t colDataItems  = localColItemsCount * localColMultiplier;
        uint32_t totalColItems = colDataItems + (options.colGrandTotals() ? localColMultiplier : 0);
        if (totalColItems == 0) totalColItems = 1;
        colItemsNode.append_attribute("count").set_value(totalColItems);

        {
            XMLNode colItem = colItemsNode.append_child("i");
            for (size_t ci = 0; ci < indices.colIndices.size(); ++ci) colItem.append_child("x");
            if (hasVirtualDataField && !virtualDataOnRows) colItem.append_child("x");
        }
        for (uint32_t ci = 1; ci < colDataItems; ++ci) {
            XMLNode  colItem = colItemsNode.append_child("i");
            uint32_t dataIdx = ci % localColMultiplier;
            if (dataIdx > 0) {
                colItem.append_attribute("r").set_value("1");
                colItem.append_attribute("i").set_value(dataIdx);
                colItem.append_child("x").append_attribute("v").set_value(dataIdx);
            }
            else {
                colItem.append_child("x").append_attribute("v").set_value(ci / localColMultiplier);
                colItem.append_child("x");
            }
        }
        for (uint32_t gi = 0; options.colGrandTotals() && gi < localColMultiplier; ++gi) {
            XMLNode colItem = colItemsNode.append_child("i");
            colItem.append_attribute("t").set_value("grand");
            if (gi > 0) colItem.append_attribute("i").set_value(gi);
            colItem.append_child("x");
        }
    }

    if (!indices.filterIndices.empty()) {
        XMLNode insertAfter = colItemsNode.empty()
                                  ? (rowItemsNode.empty() ? (rowFieldsNode.empty() ? pivotFieldsNode : rowFieldsNode) : rowItemsNode)
                                  : colItemsNode;
        XMLNode pageFieldsNode = ptRoot.insert_child_after("pageFields", insertAfter);
        pageFieldsNode.append_attribute("count").set_value(indices.filterIndices.size());
        for (int idx : indices.filterIndices) {
            XMLNode pageField = pageFieldsNode.append_child("pageField");
            pageField.append_attribute("fld").set_value(idx);
            pageField.append_attribute("hier").set_value("0");
        }
    }

    if (!indices.dataIndices.empty()) buildPivotDataFieldsXml(ptRoot, options, data);
}

void applyPivotLocationBox(XMLNode                    locNode,
                           const XLPivotTableOptions& options,
                           const PivotCacheData&      data,
                           const PivotAxisIndices&    indices)
{
    const bool     hasVirtualDataField = (options.data().size() > 1);
    const bool     virtualDataOnRows   = options.dataOnRows();
    const uint32_t numFilters          = static_cast<uint32_t>(indices.filterIndices.size());

    uint32_t rowItemsCount = 0;
    for (int idx : indices.rowIndices) {
        const XLPivotField* rf = findPivotFieldByName(options.rows(), data.headers[idx]);
        if (rf && !rf->selectedItems.empty()) rowItemsCount += static_cast<uint32_t>(rf->selectedItems.size());
        else if (static_cast<size_t>(idx) < data.sharedItemStrings.size())
            rowItemsCount += static_cast<uint32_t>(data.sharedItemStrings[idx].size());
    }
    if (rowItemsCount == 0) rowItemsCount = 1;

    uint32_t colItemsCount = 0;
    for (int idx : indices.colIndices) {
        const XLPivotField* cf = findPivotFieldByName(options.columns(), data.headers[idx]);
        if (cf && !cf->selectedItems.empty()) colItemsCount += static_cast<uint32_t>(cf->selectedItems.size());
        else if (static_cast<size_t>(idx) < data.sharedItemStrings.size())
            colItemsCount += static_cast<uint32_t>(data.sharedItemStrings[idx].size());
    }
    if (colItemsCount == 0) colItemsCount = 1;

    const uint32_t dataFieldsCount = static_cast<uint32_t>(indices.dataIndices.size());
    const uint32_t colMultiplier   = (hasVirtualDataField && !virtualDataOnRows) ? dataFieldsCount : 1;
    const uint32_t rowMultiplier   = (hasVirtualDataField && virtualDataOnRows) ? dataFieldsCount : 1;

    uint32_t totalDataCols = colItemsCount * colMultiplier;
    if (options.colGrandTotals()) totalDataCols += colMultiplier;

    uint32_t totalMemberRows = 0;
    for (int idx : indices.rowIndices) {
        if (static_cast<size_t>(idx) < data.sharedItemStrings.size())
            totalMemberRows += static_cast<uint32_t>(data.sharedItemStrings[idx].size());
        else
            totalMemberRows += rowItemsCount;
    }
    if (totalMemberRows == 0) totalMemberRows = rowItemsCount;
    uint32_t totalDataRows = totalMemberRows * rowMultiplier;
    if (options.rowGrandTotals()) totalDataRows += rowMultiplier;

    uint32_t H = static_cast<uint32_t>(indices.colIndices.size()) + ((hasVirtualDataField && !virtualDataOnRows) ? 1 : 0);
    if (H == 0) H = 1;
    uint32_t R_cols = static_cast<uint32_t>(indices.rowIndices.size()) + ((hasVirtualDataField && virtualDataOnRows) ? 1 : 0);
    if (R_cols == 0) R_cols = 1;

    const uint32_t gridWidth  = R_cols + totalDataCols;
    const uint32_t gridHeight = H + totalDataRows;

    std::string ptRange = options.locationRange();
    if (ptRange.empty() && options.targetCell().find(':') != std::string::npos) ptRange = options.targetCell();
    if (ptRange.empty()) {
        XLCellReference targetRef(options.targetCell());
        uint32_t        gridStartRow = targetRef.row() + (numFilters > 0 ? numFilters + 1 : 0);
        XLCellReference gridStartRef(gridStartRow, targetRef.column());
        XLCellReference gridEndRef(gridStartRow + gridHeight - 1, targetRef.column() + gridWidth - 1);
        ptRange = gridStartRef.address() + ":" + gridEndRef.address();
    }

    setAttr(locNode, "ref", ptRange);
    setAttr(locNode, "firstHeaderRow", 1U);
    setAttr(locNode, "firstDataRow", H + 1);
    setAttr(locNode, "firstDataCol", 1U);

    if (numFilters > 0) {
        setAttr(locNode, "rowPageCount", numFilters);
        setAttr(locNode, "colPageCount", 1U);
    }
    else {
        if (locNode.attribute("rowPageCount")) locNode.remove_attribute("rowPageCount");
        if (locNode.attribute("colPageCount")) locNode.remove_attribute("colPageCount");
    }
}

}    // namespace

std::vector<XLPivotTable> XLWorksheet::pivotTables()
{
    std::vector<XLPivotTable> result;
    std::unordered_set<std::string> seenPaths;
    auto& pkg = package();

    auto loadPivotAt = [&](const std::string& targetPath, const std::string& rId) {
        if (targetPath.empty() || !seenPaths.insert(targetPath).second) return;
        XLXmlData* xmlData = pkg.findXmlPart(targetPath, true);
        if (xmlData == nullptr) {
            if (pkg.archive().hasEntry(targetPath)) {
                xmlData = pkg.emplaceXmlPart(targetPath, rId, XLContentType::PivotTable);
            }
            else {
                return;
            }
        }
        result.emplace_back(xmlData);
    };

    // Canonical discovery: worksheet package relationships (ECMA-376).
    for (const auto& rel : relationships().relationships()) {
        if (rel.type() != XLRelationshipType::PivotTable) continue;
        std::string targetPath = resolveRelTarget(getXmlPath(), rel.target());
        loadPivotAt(targetPath, rel.id());
    }

    // Legacy dual-index: worksheet <pivotTables> (OpenXLSX-written files).
    XMLNode ptNode = xmlDocument().document_element().child("pivotTables");
    if (!ptNode.empty()) {
        for (auto pt : ptNode.children("pivotTable")) {
            std::string rId = pt.attribute("r:id").value();
            if (rId.empty()) continue;
            try {
                std::string targetPath = resolveRelTarget(getXmlPath(), relationships().relationshipById(rId).target());
                loadPivotAt(targetPath, rId);
            }
            catch (...) {
            }
        }
    }

    return result;
}

bool XLWorksheet::deletePivotTable(std::string_view name)
{
    auto& doc = parentDoc();

    std::string targetRId;
    std::string ptPath;
    XLXmlData*  ptXml = nullptr;

    for (const auto& rel : relationships().relationships()) {
        if (rel.type() != XLRelationshipType::PivotTable) continue;
        std::string path = resolveRelTarget(getXmlPath(), rel.target());
        XLXmlData*  xml  = doc.getXmlData(XLInternalAccess{}, path, true);
        if (xml == nullptr && doc.archive().hasEntry(path)) {
            xml = doc.addXmlData(XLInternalAccess{}, path, rel.id(), XLContentType::PivotTable);
        }
        if (!xml) continue;
        XLPivotTable ptObj(xml);
        if (ptObj.name() == name) {
            targetRId = rel.id();
            ptPath    = path;
            ptXml     = xml;
            break;
        }
    }

    // Fallback: legacy index only
    if (!ptXml) {
        XMLNode ptNode = xmlDocument().document_element().child("pivotTables");
        for (auto pt : ptNode.children("pivotTable")) {
            std::string rId = pt.attribute("r:id").value();
            if (rId.empty()) continue;
            try {
                std::string path = resolveRelTarget(getXmlPath(), relationships().relationshipById(rId).target());
                XLXmlData*  xml  = doc.getXmlData(XLInternalAccess{}, path, true);
                if (!xml && doc.archive().hasEntry(path))
                    xml = doc.addXmlData(XLInternalAccess{}, path, rId, XLContentType::PivotTable);
                if (!xml) continue;
                XLPivotTable ptObj(xml);
                if (ptObj.name() == name) {
                    targetRId = rId;
                    ptPath    = path;
                    ptXml     = xml;
                    break;
                }
            }
            catch (...) {
            }
        }
    }

    if (!ptXml || targetRId.empty()) return false;

    XLPivotTable ptObj(ptXml);
    uint32_t     cacheId = ptObj.xmlDocument().document_element().attribute("cacheId").as_uint(0);
    std::string  cachePath;
    try {
        cachePath = ptObj.cacheDefinition().getXmlPath();
    }
    catch (...) {
        cachePath = cachePathFromPivotTable(doc, ptObj);
    }

    // Detach sheet relationship + optional non-standard index node.
    relationships().deleteRelationship(targetRId);
    removeWorksheetPivotIndexEntry(*this, targetRId);

    // Drop pivot table part (+ companion .rels) from package.
    doc.deleteManagedXmlPart(ptPath);

    // Orphan cache GC (reference count across workbook).
    if (!cachePath.empty() && cacheId != 0) {
        const int remaining = countPivotsUsingCache(doc, cachePath);
        if (remaining == 0) {
            deleteOrphanPivotCache(doc, cachePath, cacheId);
        }
    }

    return true;
}

XLPivotTable XLWorksheet::addPivotTable(const XLPivotTableOptions& options)
{
    auto& doc = parentDoc();
    auto  wb  = doc.workbook();

    const PivotFieldRequirements reqs = validatePivotOptions(options);
    const PivotSourceResolved    src  = resolvePivotSource(*this, options.sourceRange());

    PivotCacheBinding      cacheBinding = findOrCreatePivotCache(doc, wb, src);
    const uint32_t         newCacheId   = cacheBinding.cacheId;
    XLPivotCacheDefinition cacheDef     = cacheBinding.cacheDef;
    const bool             isNewCache   = cacheBinding.isNewCache;

    auto pivotTable = doc.createPivotTable();

    std::string cacheDefRelPathFromPt = getPathARelativeToPathB(cacheDef.getXmlPath(), pivotTable.getXmlPath());
    pivotTable.relationships().addRelationship(XLRelationshipType::PivotCacheDefinition, cacheDefRelPathFromPt);

    std::string ptRelPath = getPathARelativeToPathB(pivotTable.getXmlPath(), getXmlPath());

    // Optional dual-index for older OpenXLSX readers; discovery is relationship-first.
    XMLNode ptRelPathNode = xmlDocument().document_element().child("pivotTables");
    if (ptRelPathNode.empty()) {
        XMLNode docElement = xmlDocument().document_element();
        ptRelPathNode      = ensureChild(docElement, "pivotTables", m_nodeOrder);
    }

    XLRelationshipItem ptRel;
    if (!relationships().targetExists(ptRelPath)) { ptRel = relationships().addRelationship(XLRelationshipType::PivotTable, ptRelPath); }
    else {
        ptRel = relationships().relationshipByTarget(ptRelPath);
    }

    XMLNode ptEntry = ptRelPathNode.append_child("pivotTable");
    ptEntry.append_attribute("r:id").set_value(ptRel.id().c_str());

    XMLNode cacheDefRoot = cacheDef.xmlDocument().document_element();
    XMLNode ptRoot       = pivotTable.xmlDocument().document_element();
    configurePivotTableRoot(ptRoot, options, newCacheId);

    XMLNode locNode = ptRoot.child("location");
    locNode.attribute("ref").set_value(options.targetCell().c_str());

    XMLNode pivotFieldsNode = ptRoot.child("pivotFields");
    if (pivotFieldsNode.empty()) pivotFieldsNode = ptRoot.insert_child_after("pivotFields", ptRoot.child("location"));
    pivotFieldsNode.remove_children();

    PivotCacheData   cacheData = isNewCache ? populateNewPivotCache(wb, cacheDefRoot, src, reqs) : readExistingPivotCache(cacheDefRoot);
    PivotAxisIndices indices   = resolvePivotAxisIndices(options, cacheData);

    buildPivotFieldsXml(pivotFieldsNode, options, cacheData, indices);
    buildPivotAxisAndDataXml(ptRoot, pivotFieldsNode, options, cacheData, indices);
    applyPivotLocationBox(locNode, options, cacheData, indices);

    return pivotTable;
}

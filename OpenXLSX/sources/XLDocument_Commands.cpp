/*
 * OpenXLSX-NX - Modern High-Performance C++ Excel Library
 *
 * Original work Copyright (c) 2018-2025, Kenneth Troldal Balslev and OpenXLSX contributors
 * Modified work Copyright (c) 2026, Curry Tang and OpenXLSX-NX contributors
 *
 * Distributed under the BSD 3-Clause License.
 * See LICENSE.md in the project root or https://opensource.org/licenses/BSD-3-Clause
 */

#include <algorithm>
#include <fmt/format.h>
#include <string>
#include <vector>

#include "XLContentTypes.hpp"
#include "XLDocument.hpp"
#include "XLException.hpp"
#include "XLRelationships.hpp"
#include "XLSheet.hpp"

constexpr bool THROW_ON_INVALID = true;

using namespace OpenXLSX;

void XLDocument::cmdSetSheetName(const std::string& sheetID, const std::string& sheetName, const std::string& newName)
{
    validateSheetName(newName, THROW_ON_INVALID);
    m_appProperties.setSheetName(sheetName, newName);
    m_workbook.setSheetName(sheetID, newName);
}

void XLDocument::cmdSetSheetVisibility(const std::string& sheetID, const std::string& sheetVisibility)
{
    m_workbook.setSheetVisibility(sheetID, sheetVisibility);
}

void XLDocument::cmdSetSheetIndex(const std::string& sheetID, uint16_t sheetIndex)
{
    m_workbook.setSheetIndex(querySheetName(sheetID), sheetIndex);
}

bool XLDocument::cmdSetSheetActive(const std::string& sheetID)
{
    return m_workbook.setSheetActive(sheetID);
}

void XLDocument::cmdResetCalcChain()
{
    m_archive.deleteEntry("xl/calcChain.xml");
    const auto item = std::find_if(m_data.begin(), m_data.end(), [&](const XLXmlData& theItem) {
        return theItem.getXmlPath() == "xl/calcChain.xml";
    });
    if (item != m_data.end()) m_data.erase(item);
    if (m_contentTypes.hasOverride("/xl/calcChain.xml")) m_contentTypes.deleteOverride("/xl/calcChain.xml");
    for (const auto& rel : m_wbkRelationships.relationships()) {
        if (rel.type() == XLRelationshipType::CalculationChain) m_wbkRelationships.deleteRelationship(rel);
    }
}

void XLDocument::cmdSetFullCalcOnLoad()
{
    m_workbook.setFullCalculationOnLoad();
}

void XLDocument::cmdCheckAndFixCoreProperties()
{
    if (!m_docRelationships.targetExists("docProps/core.xml"))
        m_docRelationships.addRelationship(XLRelationshipType::CoreProperties, "docProps/core.xml");
    if (!m_archive.hasEntry("docProps/core.xml"))
        m_archive.addEntry("docProps/core.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"standalone=\"yes\"?>");
    if (!hasXmlData("docProps/core.xml")) {
        m_contentTypes.addOverride("/docProps/core.xml", XLContentType::CoreProperties);
        m_data.emplace_back(this,
                            "docProps/core.xml",
                            m_docRelationships.relationshipByTarget("docProps/core.xml").id(),
                            XLContentType::CoreProperties);
    }
}

void XLDocument::cmdCheckAndFixExtendedProperties()
{
    if (!m_docRelationships.targetExists("docProps/app.xml"))
        m_docRelationships.addRelationship(XLRelationshipType::ExtendedProperties, "docProps/app.xml");
    if (!m_archive.hasEntry("docProps/app.xml"))
        m_archive.addEntry("docProps/app.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"standalone=\"yes\"?>");
    if (!hasXmlData("docProps/app.xml")) {
        m_contentTypes.addOverride("/docProps/app.xml", XLContentType::ExtendedProperties);
        m_data.emplace_back(this,
                            "docProps/app.xml",
                            m_docRelationships.relationshipByTarget("docProps/app.xml").id(),
                            XLContentType::ExtendedProperties);
    }
}

void XLDocument::cmdCheckAndFixCustomProperties()
{
    if (!m_docRelationships.targetExists("docProps/custom.xml"))
        m_docRelationships.addRelationship(XLRelationshipType::CustomProperties, "docProps/custom.xml");
    if (!m_archive.hasEntry("docProps/custom.xml"))
        m_archive.addEntry("docProps/custom.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
    if (!hasXmlData("docProps/custom.xml")) {
        m_contentTypes.addOverride("/docProps/custom.xml", XLContentType::CustomProperties);
        m_data.emplace_back(this,
                            "docProps/custom.xml",
                            m_docRelationships.relationshipByTarget("docProps/custom.xml").id(),
                            XLContentType::CustomProperties);
    }
    m_customProperties = XLCustomProperties(getXmlData("docProps/custom.xml"));
}

void XLDocument::cmdAddSharedStrings()
{
    m_contentTypes.addOverride("/xl/sharedStrings.xml", XLContentType::SharedStrings);
    m_wbkRelationships.addRelationship(XLRelationshipType::SharedStrings, "sharedStrings.xml");
    m_archive.addEntry("xl/sharedStrings.xml", "");
}

void XLDocument::cmdAddWorksheet(const std::string& sheetName, const std::string& sheetPath)
{
    validateSheetName(sheetName, THROW_ON_INVALID);
    const std::string emptyWorksheet{
        "<?xml version=\"1.0\" encoding=\"UTF-8\"standalone=\"yes\"?>\n"
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""
        " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\""
        " xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\""
        " mc:Ignorable=\"x14ac xr xr2 xr3\""
        " xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\""
        " xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\""
        " xmlns:xr2=\"http://schemas.microsoft.com/office/spreadsheetml/2015/revision2\""
        " xmlns:xr3=\"http://schemas.microsoft.com/office/spreadsheetml/2016/revision3\""
        " xr:uid=\"{00000000-0001-0000-0000-000000000000}\">"
        "<dimension ref=\"A1\"/>"
        "<sheetViews>"
        "<sheetView workbookViewId=\"0\"/>"
        "</sheetViews>"
        "<sheetFormatPr baseColWidth=\"10\" defaultRowHeight=\"16\" x14ac:dyDescent=\"0.2\"/>"
        "<sheetData/>"
        "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>"
        "</worksheet>"};
    m_contentTypes.addOverride(sheetPath, XLContentType::Worksheet);
    m_wbkRelationships.addRelationship(XLRelationshipType::Worksheet, sheetPath.substr(4));
    m_appProperties.appendSheetName(sheetName);
    m_archive.addEntry(sheetPath.substr(1), emptyWorksheet);
    auto& wsData = m_data.emplace_back(this,
                                       sheetPath.substr(1),
                                       m_wbkRelationships.relationshipByTarget(sheetPath.substr(4)).id(),
                                       XLContentType::Worksheet);
    wsData.setRawData(emptyWorksheet);
}

void XLDocument::cmdAddChartsheet(const std::string& sheetName, const std::string& sheetPath)
{
    validateSheetName(sheetName, THROW_ON_INVALID);
    const std::string emptyChartsheet{"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                                      "<chartsheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""
                                      " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                                      "<sheetViews>"
                                      "<sheetView workbookViewId=\"0\" zoomToFit=\"1\"/>"
                                      "</sheetViews>"
                                      "</chartsheet>"};
    m_contentTypes.addOverride(sheetPath, XLContentType::Chartsheet);
    m_wbkRelationships.addRelationship(XLRelationshipType::Chartsheet, sheetPath.substr(4));
    m_appProperties.appendSheetName(sheetName);
    m_archive.addEntry(sheetPath.substr(1), emptyChartsheet);
    auto& csData = m_data.emplace_back(this,
                                       sheetPath.substr(1),
                                       m_wbkRelationships.relationshipByTarget(sheetPath.substr(4)).id(),
                                       XLContentType::Chartsheet);
    csData.setRawData(emptyChartsheet);
}

void XLDocument::cmdDeleteSheet(const std::string& sheetID, const std::string& sheetName)
{
    m_appProperties.deleteSheetName(sheetName);
    std::string sheetPath = m_wbkRelationships.relationshipById(sheetID).target();
    if (sheetPath.substr(0, 4) != "/xl/") sheetPath = "/xl/" + sheetPath;
    m_archive.deleteEntry(sheetPath.substr(1));
    m_contentTypes.deleteOverride(sheetPath);
    m_wbkRelationships.deleteRelationship(sheetID);
    m_data.erase(std::find_if(m_data.begin(), m_data.end(), [&](const XLXmlData& item) {
        return item.getXmlPath() == sheetPath.substr(1);
    }));
}

void XLDocument::cmdCloneSheet(const std::string& sheetID, const std::string& cloneName)
{
    validateSheetName(cloneName, THROW_ON_INVALID);
    const auto internalID = m_workbook.createInternalSheetID();
    const auto sheetPath  = fmt::format("/xl/worksheets/sheet{}.xml", internalID);
    if (m_workbook.sheetExists(cloneName))
        throw XLInternalError("Sheet named \"" + cloneName + "\" already exists.");

    std::string sheetToClonePath = m_wbkRelationships.relationshipById(sheetID).target();
    if (sheetToClonePath.substr(0, 4) == "/xl/") sheetToClonePath = sheetToClonePath.substr(4);

    const bool               isWorksheet = (m_wbkRelationships.relationshipById(sheetID).type() == XLRelationshipType::Worksheet);
    const XLContentType      cType       = isWorksheet ? XLContentType::Worksheet : XLContentType::Chartsheet;
    const XLRelationshipType rType       = isWorksheet ? XLRelationshipType::Worksheet : XLRelationshipType::Chartsheet;

    m_contentTypes.addOverride(sheetPath, cType);
    m_wbkRelationships.addRelationship(rType, sheetPath.substr(4));
    m_appProperties.appendSheetName(cloneName);
    m_archive.addEntry(sheetPath.substr(1),
                       std::find_if(m_data.begin(), m_data.end(), [&](const XLXmlData& data) {
                           return data.getXmlPath().substr(3) == sheetToClonePath;
                       })->getRawData());
    m_data.emplace_back(this,
                        sheetPath.substr(1),
                        m_wbkRelationships.relationshipByTarget(sheetPath.substr(4)).id(),
                        cType);

    m_workbook.prepareSheetMetadata(cloneName, internalID);
}

void XLDocument::cmdAddStyles()
{
    m_contentTypes.addOverride("/xl/styles.xml", XLContentType::Styles);
    m_wbkRelationships.addRelationship(XLRelationshipType::Styles, "styles.xml");
    m_archive.addEntry("xl/styles.xml", "");
}

std::string XLDocument::querySheetName(const std::string& sheetID) const
{
    return m_workbook.sheetName(sheetID);
}

uint16_t XLDocument::querySheetIndex(const std::string& sheetID) const
{
    std::string queriedSheetName = m_workbook.sheetName(sheetID);
    try {
        return static_cast<uint16_t>(m_workbook.indexOfSheet(queriedSheetName));
    }
    catch (const std::exception&) {
        throw XLInternalError("Could not determine a sheet index for sheet named \"" + queriedSheetName + "\"");
    }
}

std::string XLDocument::querySheetVisibility(const std::string& sheetID) const
{
    return m_workbook.sheetVisibility(sheetID);
}

XLContentType XLDocument::querySheetType(const std::string& sheetID) const
{
    const XLRelationshipType t = m_wbkRelationships.relationshipById(sheetID).type();
    if (t == XLRelationshipType::Worksheet) return XLContentType::Worksheet;
    if (t == XLRelationshipType::Chartsheet) return XLContentType::Chartsheet;
    return XLContentType::Unknown;
}

bool XLDocument::querySheetIsActive(const std::string& sheetID) const
{
    return m_workbook.sheetIsActive(sheetID);
}

std::string XLDocument::querySheetRelsID(const std::string& sheetPath) const
{
    return m_wbkRelationships.relationshipByTarget(sheetPath.substr(4)).id();
}

std::string XLDocument::querySheetRelsTarget(const std::string& sheetID) const
{
    return m_wbkRelationships.relationshipById(sheetID).target();
}

XLXmlData* XLDocument::queryXmlData(const std::string& xmlPath) const
{
    const auto result = std::find_if(m_data.begin(), m_data.end(), [&](const XLXmlData& item) {
        return item.getXmlPath() == xmlPath;
    });
    if (result == m_data.end())
        throw XLInternalError("Path does not exist in zip archive (" + xmlPath + ")");
    return &*result;
}

bool XLDocument::execCommand(const XLCommand& command)
{
    switch (command.type()) {
        case XLCommandType::SetSheetName:
            cmdSetSheetName(command.getParam<std::string>("sheetID"),
                            command.getParam<std::string>("sheetName"),
                            command.getParam<std::string>("newName"));
            break;
        case XLCommandType::SetSheetVisibility:
            cmdSetSheetVisibility(command.getParam<std::string>("sheetID"), command.getParam<std::string>("sheetVisibility"));
            break;
        case XLCommandType::SetSheetIndex:
            cmdSetSheetIndex(command.getParam<std::string>("sheetID"), command.getParam<uint16_t>("sheetIndex"));
            break;
        case XLCommandType::SetSheetActive:
            return cmdSetSheetActive(command.getParam<std::string>("sheetID"));
        case XLCommandType::ResetCalcChain:
            cmdResetCalcChain();
            break;
        case XLCommandType::SetFullCalcOnLoad:
            cmdSetFullCalcOnLoad();
            break;
        case XLCommandType::CheckAndFixCoreProperties:
            cmdCheckAndFixCoreProperties();
            break;
        case XLCommandType::CheckAndFixExtendedProperties:
            cmdCheckAndFixExtendedProperties();
            break;
        case XLCommandType::CheckAndFixCustomProperties:
            cmdCheckAndFixCustomProperties();
            break;
        case XLCommandType::AddSharedStrings:
            cmdAddSharedStrings();
            break;
        case XLCommandType::AddWorksheet:
            cmdAddWorksheet(command.getParam<std::string>("sheetName"), command.getParam<std::string>("sheetPath"));
            break;
        case XLCommandType::AddChartsheet:
            cmdAddChartsheet(command.getParam<std::string>("sheetName"), command.getParam<std::string>("sheetPath"));
            break;
        case XLCommandType::DeleteSheet:
            cmdDeleteSheet(command.getParam<std::string>("sheetID"), command.getParam<std::string>("sheetName"));
            break;
        case XLCommandType::CloneSheet:
            cmdCloneSheet(command.getParam<std::string>("sheetID"), command.getParam<std::string>("cloneName"));
            break;
        case XLCommandType::AddStyles:
            cmdAddStyles();
            break;
    }
    return true;
}

XLQuery XLDocument::execQuery(const XLQuery& query) const
{
    switch (query.type()) {
        case XLQueryType::QuerySheetName:
            return XLQuery(query).setResult(querySheetName(query.getParam<std::string>("sheetID")));
        case XLQueryType::QuerySheetIndex:
            return XLQuery(query).setResult(std::to_string(querySheetIndex(query.getParam<std::string>("sheetID"))));
        case XLQueryType::QuerySheetVisibility:
            return XLQuery(query).setResult(querySheetVisibility(query.getParam<std::string>("sheetID")));
        case XLQueryType::QuerySheetType:
            return XLQuery(query).setResult(querySheetType(query.getParam<std::string>("sheetID")));
        case XLQueryType::QuerySheetIsActive:
            return XLQuery(query).setResult(querySheetIsActive(query.getParam<std::string>("sheetID")));
        case XLQueryType::QuerySheetID:
            return XLQuery(query).setResult(querySheetVisibility(query.getParam<std::string>("sheetID")));
        case XLQueryType::QuerySheetRelsID:
            return XLQuery(query).setResult(querySheetRelsID(query.getParam<std::string>("sheetPath")));
        case XLQueryType::QuerySheetRelsTarget:
            return XLQuery(query).setResult(querySheetRelsTarget(query.getParam<std::string>("sheetID")));
        case XLQueryType::QuerySharedStrings:
            return XLQuery(query).setResult(m_sharedStrings);
        case XLQueryType::QueryXmlData:
            return XLQuery(query).setResult(queryXmlData(query.getParam<std::string>("xmlPath")));
        default:
            throw XLInternalError("XLDocument::execQuery: unknown query type " + std::to_string(static_cast<uint8_t>(query.type())));
    }
}

XLQuery XLDocument::execQuery(const XLQuery& query) { return static_cast<const XLDocument&>(*this).execQuery(query); }

/*
 * OpenXLSX-NX - Modern High-Performance C++ Excel Library
 *
 * Original work Copyright (c) 2018-2025, Kenneth Troldal Balslev and OpenXLSX contributors
 * Modified work Copyright (c) 2026, Curry Tang and OpenXLSX-NX contributors
 *
 * Distributed under the BSD 3-Clause License.
 * See LICENSE.md in the project root or https://opensource.org/licenses/BSD-3-Clause
 */

#include <OpenXLSX.hpp>
#include "XLMergeCells.hpp"

#include <catch2/catch_all.hpp>
#include "TestHelpers.hpp"
#include <string>

using namespace OpenXLSX;

namespace { 
inline const std::string& __global_unique_testXLRowColInsertDelete_0() {
    static std::string name = OpenXLSX::TestHelpers::getUniqueFilename("__testInsDelRow_formulaInsert_xlsx") + ".xlsx";
    return name;
}

inline const std::string& __global_unique_testXLRowColInsertDelete_1() {
    static std::string name = OpenXLSX::TestHelpers::getUniqueFilename("__testInsDelRow_multiInsert_xlsx") + ".xlsx";
    return name;
}

inline const std::string& __global_unique_testXLRowColInsertDelete_2() {
    static std::string name = OpenXLSX::TestHelpers::getUniqueFilename("__testInsDelCol_basic_xlsx") + ".xlsx";
    return name;
}

inline const std::string& __global_unique_testXLRowColInsertDelete_3() {
    static std::string name = OpenXLSX::TestHelpers::getUniqueFilename("__testInsDelRow_merge_xlsx") + ".xlsx";
    return name;
}

inline const std::string& __global_unique_testXLRowColInsertDelete_4() {
    static std::string name = OpenXLSX::TestHelpers::getUniqueFilename("__testInsDelRow_mergeEdgeCases_xlsx") + ".xlsx";
    return name;
}

inline const std::string& __global_unique_testXLRowColInsertDelete_5() {
    static std::string name = OpenXLSX::TestHelpers::getUniqueFilename("__testInsDelCol_insert_xlsx") + ".xlsx";
    return name;
}

inline const std::string& __global_unique_testXLRowColInsertDelete_6() {
    static std::string name = OpenXLSX::TestHelpers::getUniqueFilename("__testInsDelRow_mergeInsert_xlsx") + ".xlsx";
    return name;
}

inline const std::string& __global_unique_testXLRowColInsertDelete_7() {
    static std::string name = OpenXLSX::TestHelpers::getUniqueFilename("__testInsDelRow_formula_xlsx") + ".xlsx";
    return name;
}

inline const std::string& __global_unique_testXLRowColInsertDelete_8() {
    static std::string name = OpenXLSX::TestHelpers::getUniqueFilename("__testInsDelCol_formula_xlsx") + ".xlsx";
    return name;
}

inline const std::string& __global_unique_testXLRowColInsertDelete_9() {
    static std::string name = OpenXLSX::TestHelpers::getUniqueFilename("__testInsDelRow_multi_xlsx") + ".xlsx";
    return name;
}

inline const std::string& __global_unique_testXLRowColInsertDelete_10() {
    static std::string name = OpenXLSX::TestHelpers::getUniqueFilename("__testInsDelRow_basic_xlsx") + ".xlsx";
    return name;
}

inline const std::string& __global_unique_testXLRowColInsertDelete_11() {
    static std::string name = OpenXLSX::TestHelpers::getUniqueFilename("__testInsDelRow_insert_xlsx") + ".xlsx";
    return name;
}
} // namespace


// =============================================================================
// Row Insert / Delete Tests
// =============================================================================

TEST_CASE("XLRowColInsertDeleteTests", "[XLRowColInsertDelete]")
{
    SECTION("deleteRow basic — subsequent rows shift up")
    {
        XLDocument doc;
        doc.create(__global_unique_testXLRowColInsertDelete_10(), XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        wks.cell("A1").value() = "Row1";
        wks.cell("A2").value() = "Row2";
        wks.cell("A3").value() = "Row3";
        wks.cell("A4").value() = "Row4";

        // Delete row 2 — rows 3,4 should slide to 2,3
        wks.deleteRow(2, 1);

        REQUIRE(wks.cell("A1").value().getString() == "Row1");
        REQUIRE(wks.cell("A2").value().getString() == "Row3");
        REQUIRE(wks.cell("A3").value().getString() == "Row4");
        REQUIRE(wks.cell("A4").value().type() == XLValueType::Empty);

        doc.close();
    }

    SECTION("insertRow basic — existing rows shift down")
    {
        XLDocument doc;
        doc.create(__global_unique_testXLRowColInsertDelete_11(), XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        wks.cell("A1").value() = "Row1";
        wks.cell("A2").value() = "Row2";
        wks.cell("A3").value() = "Row3";

        // Insert one empty row before row 2 — rows 2,3 should become 3,4
        wks.insertRow(2, 1);

        REQUIRE(wks.cell("A1").value().getString() == "Row1");
        REQUIRE(wks.cell("A2").value().type() == XLValueType::Empty);    // new empty row
        REQUIRE(wks.cell("A3").value().getString() == "Row2");
        REQUIRE(wks.cell("A4").value().getString() == "Row3");

        doc.close();
    }

    SECTION("deleteRow multi-count — removes multiple rows and shifts")
    {
        XLDocument doc;
        doc.create(__global_unique_testXLRowColInsertDelete_9(), XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        for (int i = 1; i <= 5; ++i) wks.cell(static_cast<uint32_t>(i), 1).value() = i * 10;

        // Delete rows 2 and 3 — rows 4,5 should become rows 2,3
        wks.deleteRow(2, 2);

        REQUIRE(wks.cell("A1").value().get<int>() == 10);
        REQUIRE(wks.cell("A2").value().get<int>() == 40);
        REQUIRE(wks.cell("A3").value().get<int>() == 50);
        REQUIRE(wks.cell("A4").value().type() == XLValueType::Empty);

        doc.close();
    }

    SECTION("insertRow multi-count — inserts multiple empty rows")
    {
        XLDocument doc;
        doc.create(__global_unique_testXLRowColInsertDelete_1(), XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        wks.cell("A1").value() = 100;
        wks.cell("A2").value() = 200;

        // Insert 3 rows before row 2
        wks.insertRow(2, 3);

        REQUIRE(wks.cell("A1").value().get<int>() == 100);
        REQUIRE(wks.cell("A2").value().type() == XLValueType::Empty);
        REQUIRE(wks.cell("A3").value().type() == XLValueType::Empty);
        REQUIRE(wks.cell("A4").value().type() == XLValueType::Empty);
        REQUIRE(wks.cell("A5").value().get<int>() == 200);

        doc.close();
    }

    SECTION("deleteRow updates formulas in cells below")
    {
        XLDocument doc;
        doc.create(__global_unique_testXLRowColInsertDelete_7(), XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        wks.cell("A1").value()   = 1;
        wks.cell("A2").value()   = 2;
        wks.cell("A3").value()   = 3;
        wks.cell("A4").value()   = 4;
        wks.cell("A5").formula() = "=SUM(A1:A4)";    // formula in row 5, above result

        // Delete row 2 — formula range A1:A4 should become A1:A3
        wks.deleteRow(2, 1);

        std::string formulaAfter = wks.cell("A4").formula();
        // After delete: row 5 became row 4, formula must reference A1:A3
        REQUIRE(formulaAfter.find("A3") != std::string::npos);
        REQUIRE(formulaAfter.find("A4") == std::string::npos);

        doc.close();
    }

    SECTION("insertRow updates formula references")
    {
        XLDocument doc;
        doc.create(__global_unique_testXLRowColInsertDelete_0(), XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        wks.cell("A1").value()   = 10;
        wks.cell("A2").value()   = 20;
        wks.cell("A3").formula() = "=A1+A2";    // references A1 and A2

        // Insert row before row 2 — A2 reference in the formula on (original) row 3
        // should become A3 (row 3 is pushed to row 4); A1 stay unchanged.
        wks.insertRow(2, 1);

        // Original row 3 is now row 4
        std::string formulaAfter = wks.cell("A4").formula();
        REQUIRE(formulaAfter.find("A1") != std::string::npos);
        REQUIRE(formulaAfter.find("A3") != std::string::npos);    // A2 → A3

        doc.close();
    }

    SECTION("deleteRow updates mergeCells below")
    {
        XLDocument doc;
        doc.create(__global_unique_testXLRowColInsertDelete_3(), XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        // Merge in row 1 (above delete) — should be unchanged
        wks.mergeCells("A1:B1");
        // Merge in row 4 (below delete) — should shift up by 2
        wks.mergeCells("A4:B5");

        // Delete rows 2 and 3
        wks.deleteRow(2, 2);

        REQUIRE(wks.merges().mergeExists("A1:B1"));    // unchanged
        REQUIRE(wks.merges().mergeExists("A2:B3"));    // shifted up by 2

        doc.close();
    }

    SECTION("deleteRow edge cases: collapsing and destruction of mergeCells")
    {
        XLDocument doc;
        doc.create(__global_unique_testXLRowColInsertDelete_4(), XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        // 1. Merge cell that will be partially deleted (shrink/collapse)
        wks.mergeCells("A1:A5");    // 5 rows tall

        // 2. Merge cell that will be entirely engulfed and destroyed
        wks.mergeCells("C3:D4");    // 2 rows tall, exists entirely within the blast radius

        // 3. Merge cell overlapping the bottom edge of the deletion
        wks.mergeCells("F4:G6");    // 3 rows tall

        // Delete row 3 and 4 (count = 2)
        wks.deleteRow(3, 2);

        // A1:A5 should collapse by 2 rows -> A1:A3
        REQUIRE(wks.merges().mergeExists("A1:A3"));
        REQUIRE_FALSE(wks.merges().mergeExists("A1:A5"));

        // C3:D4 was entirely inside rows 3-4, it should be annihilated
        REQUIRE_FALSE(wks.merges().mergeExists("C3:D4"));
        // Ensure it didn't mutate into a 0-height or negative-height invalid merge
        REQUIRE_FALSE(wks.merges().mergeExists("C3:D2"));
        REQUIRE_FALSE(wks.merges().mergeExists("C3:D3"));

        // F4:G6 had its top half deleted and bottom half shifted up.
        // Original rows: 4, 5, 6. Deleted 3, 4.
        // Row 4 is gone. Row 5 becomes 3. Row 6 becomes 4.
        // It should collapse into F3:G4.
        REQUIRE(wks.merges().mergeExists("F3:G4"));
        REQUIRE_FALSE(wks.merges().mergeExists("F4:G6"));

        doc.close();
    }

    SECTION("insertRow updates mergeCells at/below insertion point")
    {
        XLDocument doc;
        doc.create(__global_unique_testXLRowColInsertDelete_6(), XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        wks.mergeCells("A1:B1");    // above insertion point — should not move
        wks.mergeCells("A3:B4");    // at/below insertion point — should shift down

        wks.insertRow(2, 1);    // insert 1 row before row 2

        REQUIRE(wks.merges().mergeExists("A1:B1"));    // unchanged
        REQUIRE(wks.merges().mergeExists("A4:B5"));    // shifted from A3:B4 to A4:B5

        doc.close();
    }

    // =============================================================================
    // Column Insert / Delete Tests
    // =============================================================================

    SECTION("deleteColumn basic — subsequent columns shift left")
    {
        XLDocument doc;
        doc.create(__global_unique_testXLRowColInsertDelete_2(), XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        wks.cell("A1").value() = "ColA";
        wks.cell("B1").value() = "ColB";
        wks.cell("C1").value() = "ColC";
        wks.cell("D1").value() = "ColD";

        // Delete column B (col 2)
        wks.deleteColumn(2, 1);

        REQUIRE(wks.cell("A1").value().getString() == "ColA");
        REQUIRE(wks.cell("B1").value().getString() == "ColC");
        REQUIRE(wks.cell("C1").value().getString() == "ColD");
        REQUIRE(wks.cell("D1").value().type() == XLValueType::Empty);

        doc.close();
    }

    SECTION("insertColumn basic — existing columns shift right")
    {
        XLDocument doc;
        doc.create(__global_unique_testXLRowColInsertDelete_5(), XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        wks.cell("A1").value() = "ColA";
        wks.cell("B1").value() = "ColB";
        wks.cell("C1").value() = "ColC";

        // Insert one empty column before column B (col 2)
        wks.insertColumn(2, 1);

        REQUIRE(wks.cell("A1").value().getString() == "ColA");
        REQUIRE(wks.cell("B1").value().type() == XLValueType::Empty);    // new empty column
        REQUIRE(wks.cell("C1").value().getString() == "ColB");
        REQUIRE(wks.cell("D1").value().getString() == "ColC");

        doc.close();
    }

    SECTION("deleteColumn updates formulas")
    {
        XLDocument doc;
        doc.create(__global_unique_testXLRowColInsertDelete_8(), XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        wks.cell("A1").value()   = 1;
        wks.cell("B1").value()   = 2;
        wks.cell("C1").value()   = 3;
        wks.cell("D1").formula() = "=SUM(A1:C1)";

        // Delete column B — range should become A1:B1, D1→C1
        wks.deleteColumn(2, 1);

        std::string formulaAfter = wks.cell("C1").formula();    // D1 → C1
        REQUIRE(formulaAfter.find("B1") != std::string::npos);
        REQUIRE(formulaAfter.find("C1") == std::string::npos);

        doc.close();
    }

    SECTION("cross-sheet protection, absolute refs, #REF!, and definedNames sync")
    {
        std::string path = OpenXLSX::TestHelpers::getUniqueFilename("__testShift_crossSheet") + ".xlsx";
        XLDocument  doc;
        doc.create(path, XLForceOverwrite);
        auto s1 = doc.workbook().worksheet("Sheet1");
        doc.workbook().addWorksheet("Sheet2");
        doc.workbook().addWorksheet("S2");
        auto s2 = doc.workbook().worksheet("Sheet2");

        s1.cell("A5").value()   = 100;
        s1.cell("B2").formula() = "=$A$5+Sheet2!A5+S2!A5+LOG10(100)";
        s1.cell("B3").formula() = "=A2+SUM(A2:A3)";
        s2.cell("C1").formula() = "=Sheet1!$A$5+Sheet1!A2";
        doc.workbook().definedNames().append("TargetCell", "Sheet1!$A$5");

        // Insert 2 rows at row 4: A5 -> A7, Sheet2!A5 & S2!A5 untouched, LOG10 untouched
        s1.insertRow(4, 2);
        REQUIRE(s1.cell("B2").formula().get() == "=$A$7+Sheet2!A5+S2!A5+LOG10(100)");
        REQUIRE(s2.cell("C1").formula().get() == "=Sheet1!$A$7+Sheet1!A2");
        REQUIRE(doc.workbook().definedNames().get("TargetCell").refersTo() == "Sheet1!$A$7");

        // Delete rows 2..3 (count=2): B2/B3 removed; Sheet2's Sheet1!A2 -> Sheet1!#REF!, Sheet1!$A$7 -> Sheet1!$A$5
        s1.cell("B1").formula() = "=A2+SUM(A2:A3)+A7";
        s1.deleteRow(2, 2);
        REQUIRE(s1.cell("B1").formula().get() == "=#REF!+SUM(#REF!)+A5");
        REQUIRE(s2.cell("C1").formula().get() == "=Sheet1!$A$5+Sheet1!#REF!");

        doc.close();
        std::remove(path.c_str());
    }

    SECTION("shared formula split by row delete materializes without silent corruption")
    {
        std::string path = OpenXLSX::TestHelpers::getUniqueFilename("__testShift_sharedFormula") + ".xlsx";
        XLDocument  doc;
        doc.create(path, XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        wks.cell("B1").value() = 10;
        wks.cell("B2").value() = 20;
        wks.cell("B3").value() = 30;
        wks.cell("B4").value() = 40;
        // Build OOXML shared formula group D3:D6 with master D3 = B1 (followers D4=B2, D5=B3, D6=B4)
        wks.cell("D3").formula() = "B1";
        wks.cell("D4").formula() = "";
        wks.cell("D5").formula() = "";
        wks.cell("D6").formula() = "";
        XMLNode sd = wks.xmlDocument().document_element().child("sheetData");
        for (XMLNode row : sd.children("row")) {
            uint32_t r = row.attribute("r").as_uint();
            if (r < 3 || r > 6) continue;
            for (XMLNode c : row.children("c")) {
                if (std::string_view(c.attribute("r").value()) != ("D" + std::to_string(r))) continue;
                XMLNode f = c.child("f");
                if (f.empty()) f = c.append_child("f");
                f.append_attribute("t").set_value("shared");
                f.append_attribute("si").set_value("0");
                if (r == 3) {
                    f.append_attribute("ref").set_value("D3:D6");
                    f.text().set("B1");
                }
                else {
                    f.text().set("");
                }
            }
        }

        // Delete row 5: D6 (which referenced B4) moves to D5 and must still reference B4, NOT B3!
        wks.deleteRow(5, 1);

        REQUIRE(wks.cell("D3").formula().get() == "B1");
        REQUIRE(wks.cell("D4").formula().get() == "B2");
        REQUIRE(wks.cell("D5").formula().get() == "B4");

        doc.close();
        std::remove(path.c_str());
    }

    SECTION("conditional formatting, hyperlinks, comments, and tables shift together")
    {
        std::string path = OpenXLSX::TestHelpers::getUniqueFilename("__testShift_subsystems") + ".xlsx";
        XLDocument  doc;
        doc.create(path, XLForceOverwrite);
        auto wks = doc.workbook().worksheet("Sheet1");

        wks.cell("A3").value() = "Name";
        wks.cell("B3").value() = "Val";
        wks.cell("A4").value() = "x";
        wks.cell("B4").value() = 42;

        wks.tables().add("Tbl1", "A3:B4");
        wks.addHyperlink("A4", "https://example.com");
        wks.comments().set("B4", "Note on B4", "Author");
        wks.addConditionalFormatting("B4:B6", XLFormulaRule("=B4>10"));

        wks.insertRow(2, 2);

        REQUIRE(wks.tables()[0].rangeReference() == "A5:B6");
        REQUIRE_FALSE(wks.hasHyperlink("A4"));
        REQUIRE(wks.hasHyperlink("A6"));
        REQUIRE(wks.comments().get("B6") == "Note on B4");
        REQUIRE(wks.conditionalFormats()[0].sqref() == "B6:B8");
        REQUIRE(wks.conditionalFormats()[0].cfRules()[0].formula() == "=B6>10");

        doc.close();
        std::remove(path.c_str());
    }

    SECTION("sheet name quoting and formula sheet-rename rules match Excel")
    {
        REQUIRE(quoteSheetNameIfNeeded("Sheet1") == "Sheet1");
        REQUIRE(quoteSheetNameIfNeeded("Sheet_1.a") == "Sheet_1.a");
        REQUIRE(quoteSheetNameIfNeeded("My Sheet") == "'My Sheet'");
        REQUIRE(quoteSheetNameIfNeeded("Q1-2026") == "'Q1-2026'");
        REQUIRE(quoteSheetNameIfNeeded("Bob's") == "'Bob''s'");
        REQUIRE(quoteSheetNameIfNeeded("2026Data") == "'2026Data'");
        REQUIRE(quoteSheetNameIfNeeded("TRUE") == "'TRUE'");
        REQUIRE(quoteSheetNameIfNeeded("false") == "'false'");
        REQUIRE(quoteSheetNameIfNeeded("A1") == "'A1'");
        REQUIRE(quoteSheetNameIfNeeded("XFD1") == "'XFD1'");
        REQUIRE(quoteSheetNameIfNeeded("XFE1") == "XFE1");
        REQUIRE(quoteSheetNameIfNeeded("R") == "'R'");
        REQUIRE(quoteSheetNameIfNeeded("C") == "'C'");
        REQUIRE(quoteSheetNameIfNeeded("RC") == "'RC'");
        REQUIRE(quoteSheetNameIfNeeded("R1_data") == "'R1_data'");
        REQUIRE(quoteSheetNameIfNeeded("C16384Z") == "'C16384Z'");
        REQUIRE(quoteSheetNameIfNeeded("C16385Z") == "C16385Z");

        // String literal and longer prefix MySheet1! must remain untouched
        REQUIRE(rewriteSheetNameInFormula("=Sheet1!A1+MySheet1!A1+\"Sheet1!A1\"", "Sheet1", "Q1-2026") ==
                "='Q1-2026'!A1+MySheet1!A1+\"Sheet1!A1\"");
        REQUIRE(rewriteSheetNameInFormula("='Bob''s'!B2:B5", "Bob's", "Data") == "=Data!B2:B5");
    }

    SECTION("cmdResetCalcChain removes calcChain part, override, and relationship")
    {
        std::string path = OpenXLSX::TestHelpers::getUniqueFilename("__testShift_calcChain") + ".xlsx";
        XLDocument  doc;
        doc.create(path, XLForceOverwrite);
        doc.archive().addEntry("xl/calcChain.xml", "<calcChain xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"/>");
        doc.contentTypes().addOverride("/xl/calcChain.xml", XLContentType::CalculationChain);
        doc.workbookRelationships().addRelationship(XLRelationshipType::CalculationChain, "calcChain.xml");

        doc.cmdResetCalcChain();

        REQUIRE_FALSE(doc.archive().hasEntry("xl/calcChain.xml"));
        REQUIRE_FALSE(doc.contentTypes().hasOverride("/xl/calcChain.xml"));
        bool hasCalcRel = false;
        for (const auto& rel : doc.workbookRelationships().relationships()) {
            if (rel.type() == XLRelationshipType::CalculationChain) hasCalcRel = true;
        }
        REQUIRE_FALSE(hasCalcRel);

        doc.close();
        std::remove(path.c_str());
    }
}

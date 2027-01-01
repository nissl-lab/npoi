/* ====================================================================
   Licensed to the Apache Software Foundation (ASF) under one or more
   contributor license agreements.  See the NOTICE file distributed with
   this work for Additional information regarding copyright ownership.
   The ASF licenses this file to You under the Apache License, Version 2.0
   (the "License"); you may not use this file except in compliance with
   the License.  You may obtain a copy of the License at

       http://www.apache.org/licenses/LICENSE-2.0

   Unless required by applicable law or agreed to in writing, software
   distributed under the License is distributed on an "AS IS" BASIS,
   WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
   See the License for the specific language governing permissions and
   limitations under the License.
==================================================================== */

namespace TestCases.SS.Formula
{
    using System;

    using NPOI.OpenXmlFormats.Spreadsheet;
    using NPOI.SS;
    using NPOI.SS.UserModel;
    using NPOI.SS.Util;
    using NPOI.XSSF;
    using NPOI.XSSF.UserModel;
    using NUnit.Framework;using NUnit.Framework.Legacy;

    /**
     * Tests Excel Table expressions (structured references)
     * @see <a href="https://support.office.com/en-us/article/Using-structured-references-with-Excel-tables-F5ED2452-2337-4F71-BED3-C8AE6D2B276E">
     *         Excel Structured Reference Syntax
     *      </a>
     */
    [TestFixture]
    public class TestStructuredReferences
    {

        /**
         * Test the regular expression used in INDIRECT() Evaluation to recognize structured references
         */
        [Test]
        public void TestTableExpressionSyntax()
        {
            ClassicAssert.IsTrue(Table.IsStructuredReference.Match("abc[col1]").Success, "Valid structured reference syntax didn't match expression");
            ClassicAssert.IsTrue(Table.IsStructuredReference.Match("_abc[col1]").Success, "Valid structured reference syntax didn't match expression");
            ClassicAssert.IsTrue(Table.IsStructuredReference.Match("_[col1]").Success, "Valid structured reference syntax didn't match expression");
            ClassicAssert.IsTrue(Table.IsStructuredReference.Match("\\[col1]").Success, "Valid structured reference syntax didn't match expression");
            ClassicAssert.IsTrue(Table.IsStructuredReference.Match("\\[col1]").Success, "Valid structured reference syntax didn't match expression");
            ClassicAssert.IsTrue(Table.IsStructuredReference.Match("\\[#This Row]").Success, "Valid structured reference syntax didn't match expression");
            ClassicAssert.IsTrue(Table.IsStructuredReference.Match("\\[ [col1], [col2] ]").Success, "Valid structured reference syntax didn't match expression");

            // can't have a space between the table name and open bracket
            ClassicAssert.IsFalse(Table.IsStructuredReference.Match("\\abc [ [col1], [col2] ]").Success, "Invalid structured reference syntax didn't fail expression");
        }

        [Test]
        public void TestTableFormulas()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("StructuredReferences.xlsx");
            try
            {

                IFormulaEvaluator eval = new XSSFFormulaEvaluator(wb);
                XSSFSheet tableSheet = wb.GetSheet("Table") as XSSFSheet;
                XSSFSheet formulaSheet = wb.GetSheet("Formulas") as XSSFSheet;

                Confirm(eval, tableSheet.GetRow(5).GetCell(0), 49);
                Confirm(eval, formulaSheet.GetRow(0).GetCell(0), 209);
                Confirm(eval, formulaSheet.GetRow(1).GetCell(0), "one");

                // test changing a table value, to see if the caches are properly Cleared
                // Issue 59814

                // this test passes before the fix for 59814
                tableSheet.GetRow(1).GetCell(1).SetCellValue("ONEA");
                Confirm(eval, formulaSheet.GetRow(1).GetCell(0), "ONEA");

                // test Adding a row to a table, issue 59814
                IRow newRow = tableSheet.GetRow(7);
                if (newRow == null) newRow = tableSheet.CreateRow(7);
                newRow.CreateCell(0, CellType.Formula).CellFormula = (/*setter*/"\\_Prime.1[[#This Row],[@Number]]*\\_Prime.1[[#This Row],[@Number]]");
                newRow.CreateCell(1, CellType.String).SetCellValue("thirteen");
                newRow.CreateCell(2, CellType.Numeric).SetCellValue(13);

                // update Table
                XSSFTable table = wb.GetTable("\\_Prime.1");
                AreaReference newArea = wb.GetCreationHelper().CreateAreaReference(
                    table.StartCellReference,
                    new CellReference(table.EndRowIndex + 1, table.EndColIndex));

                String newAreaStr = newArea.FormatAsString();
                table.GetCTTable().@ref = (/*setter*/newAreaStr);
                table.GetCTTable().autoFilter.@ref = (/*setter*/newAreaStr);
                table.UpdateHeaders();
                table.UpdateReferences();

                // these fail before the fix for 59814
                Confirm(eval, tableSheet.GetRow(7).GetCell(0), 13 * 13);
                Confirm(eval, formulaSheet.GetRow(0).GetCell(0), 209 + 13 * 13);

            }
            finally
            {
                wb.Close();
            }
        }

        /**
         * INDIRECT() with a structured reference to a table that does not exist must evaluate to
         * #REF!, not fail evaluation outright. Indirect only handles FormulaParseException, so this
         * depends on the workbook's table lookup returning null for an unknown name (as it
         * documents) rather than throwing KeyNotFoundException past Indirect's handler.
         */
        [Test]
        public void TestIndirectWithUnknownTableName()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("StructuredReferences.xlsx");
            try
            {
                IFormulaEvaluator eval = new XSSFFormulaEvaluator(wb);
                XSSFSheet formulaSheet = wb.GetSheet("Formulas") as XSSFSheet;

                ICell cell = formulaSheet.CreateRow(10).CreateCell(0, CellType.Formula);
                cell.CellFormula = (/*setter*/"INDIRECT(\"NoSuchTable[#Data]\")");

                CellValue cv = eval.Evaluate(cell);

                ClassicAssert.AreEqual(CellType.Error, cv.CellType,
                    "An unknown table name should evaluate to an error, not throw");
                ClassicAssert.AreEqual(FormulaError.REF.Code, cv.ErrorValue);
            }
            finally
            {
                wb.Close();
            }
        }

        /**
         * INDIRECT() with a structured reference that is syntactically valid but designates no
         * range must evaluate to #REF! rather than failing evaluation. These parse to an error Ptg,
         * which ParseStructuredReference surfaces as InvalidOperationException.
         */
        [TestCase("\\_Prime.1[#Totals]", TestName = "TestIndirectUnresolvable_TotalsOnTableWithNoTotalsRow")]
        [TestCase("\\_Prime.1[#This Row]", TestName = "TestIndirectUnresolvable_ThisRowOutsideTable")]
        public void TestIndirectWithUnresolvableStructuredReference(String reference)
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("StructuredReferences.xlsx");
            try
            {
                IFormulaEvaluator eval = new XSSFFormulaEvaluator(wb);
                XSSFSheet formulaSheet = wb.GetSheet("Formulas") as XSSFSheet;

                // Row 20 is well outside \_Prime.1 (A1:C7), so [#This Row] cannot resolve either.
                ICell cell = formulaSheet.CreateRow(20).CreateCell(0, CellType.Formula);
                cell.CellFormula = (/*setter*/"INDIRECT(\"" + reference + "\")");

                CellValue cv = eval.Evaluate(cell);

                ClassicAssert.AreEqual(CellType.Error, cv.CellType,
                    "An unresolvable structured reference should evaluate to an error, not throw");
                ClassicAssert.AreEqual(FormulaError.REF.Code, cv.ErrorValue);
            }
            finally
            {
                wb.Close();
            }
        }

        // Sheet "Data" with table "Sales" at B3:D7: a header row, three data rows and a totals row.
        // Column "Share" is calculated.
        private static XSSFWorkbook CreateWorkbookWithTotalsRow(string shareFormula)
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            XSSFSheet sheet = (XSSFSheet)wb.CreateSheet("Data");
            string[] headers = { "Item", "Amount", "Share" };
            for (int r = 2; r <= 6; r++)
            {
                IRow row = sheet.CreateRow(r);
                for (int c = 0; c < headers.Length; c++)
                {
                    row.CreateCell(c + 1).SetCellValue(r == 2 ? headers[c] : "");
                }
            }

            XSSFTable table = sheet.CreateTable();
            table.Name = "Sales";
            table.DisplayName = "Sales";
            CT_Table ctTable = table.GetCTTable();
            ctTable.@ref = "B3:D7";
            ctTable.totalsRowCount = 1;
            ctTable.AddNewTableColumns();
            for (int c = 0; c < headers.Length; c++)
            {
                CT_TableColumn column = ctTable.tableColumns.AddNewTableColumn();
                column.id = (uint)(c + 1);
                column.name = headers[c];
            }
            ctTable.tableColumns.count = (uint)headers.Length;
            ctTable.tableColumns.tableColumn[2].calculatedColumnFormula = new CT_TableFormula { Value = shareFormula };
            table.UpdateReferences();

            for (int r = 3; r <= 5; r++)
            {
                sheet.GetRow(r).GetCell(2).SetCellValue(r * 10);
                sheet.GetRow(r).GetCell(3).SetCellFormula(shareFormula);
            }
            sheet.GetRow(6).GetCell(2).SetCellFormula("SUBTOTAL(109,Sales[Amount])");
            return wb;
        }

        [Test]
        public void TestShiftRowsKeepsCalculatedColumnFormula()
        {
            const string formula = "Sales[[#Totals],[Amount]]";
            using XSSFWorkbook wb = CreateWorkbookWithTotalsRow(formula);
            XSSFSheet sheet = (XSSFSheet)wb.GetSheet("Data");
            XSSFTable table = sheet.GetTables()[0];

            // make room for another data row, then grow the table to include it
            sheet.ShiftRows(6, 6, 1);
            table.CellReferences = new AreaReference("B3:D8", SpreadsheetVersion.EXCEL2007);
            sheet.CreateRow(6).CreateCell(2).SetCellValue(60);

            for (int r = 3; r <= 5; r++)
            {
                ClassicAssert.AreEqual(formula, sheet.GetRow(r).GetCell(3).CellFormula);
            }
            ClassicAssert.AreEqual("SUBTOTAL(109,Sales[Amount])", sheet.GetRow(7).GetCell(2).CellFormula);
            Confirm(new XSSFFormulaEvaluator(wb), sheet.GetRow(4).GetCell(3), 30 + 40 + 50 + 60);
        }

        [Test]
        public void TestShiftRowsMovesOnlyCellReferencesNextToStructuredReferences()
        {
            using XSSFWorkbook wb = CreateWorkbookWithTotalsRow("Sales[[#Totals],[Amount]]*$C$7");
            ISheet sheet = wb.GetSheet("Data");
            ICell other = wb.CreateSheet("Other").CreateRow(0).CreateCell(0);
            other.SetCellFormula("SUM(Sales[[Amount]:[Share]],Data!C7)+Data!C4");

            sheet.ShiftRows(6, 6, 1);

            ClassicAssert.AreEqual("Sales[[#Totals],[Amount]]*$C$8", sheet.GetRow(3).GetCell(3).CellFormula);
            ClassicAssert.AreEqual("SUM(Sales[[Amount]:[Share]],Data!C8)+Data!C4", other.CellFormula);
        }

        [Test]
        public void TestShiftColumnsKeepsStructuredReferences()
        {
            using XSSFWorkbook wb = CreateWorkbookWithTotalsRow("Sales[[#Totals],[Amount]]");
            XSSFSheet sheet = (XSSFSheet)wb.GetSheet("Data");
            ICell other = wb.CreateSheet("Other").CreateRow(0).CreateCell(0);
            other.SetCellFormula("SUM(Sales[Share])+Data!D4");

            sheet.ShiftColumns(3, 3, 1);

            ClassicAssert.AreEqual("Sales[[#Totals],[Amount]]", sheet.GetRow(3).GetCell(4).CellFormula);
            ClassicAssert.AreEqual("SUM(Sales[Share])+Data!E4", other.CellFormula);
        }

        [Test]
        public void TestRenameSheetKeepsStructuredReferences()
        {
            using XSSFWorkbook wb = CreateWorkbookWithTotalsRow("Sales[[#Totals],[Amount]]");
            ICell other = wb.CreateSheet("Other").CreateRow(0).CreateCell(0);
            other.SetCellFormula("SUM(Sales[Amount])+Data!C4");

            wb.SetSheetName(0, "Renamed");

            ClassicAssert.AreEqual("SUM(Sales[Amount])+Renamed!C4", other.CellFormula);
        }

        [TestCase(true, "B5:D9")]
        [TestCase(false, "D3:F7")]
        public void TestRelocateTableAndUpdateReferences(bool shiftRows, string newRange)
        {
            const string formula = "Sales[[#Totals],[Amount]]";
            using XSSFWorkbook wb = CreateWorkbookWithTotalsRow(formula);
            XSSFSheet sheet = (XSSFSheet)wb.GetSheet("Data");
            XSSFTable table = sheet.GetTables()[0];
            sheet.GetRow(5).GetCell(2).SetCellValue(139);
            sheet.GetRow(4).GetCell(3).SetCellFormula("7+1");

            if (shiftRows)
            {
                sheet.ShiftRows(2, 6, 2);
            }
            else
            {
                sheet.ShiftColumns(1, 3, 2);
            }
            table.CellReferences = new AreaReference(newRange, SpreadsheetVersion.EXCEL2007);

            using XSSFWorkbook reopened = XSSFTestDataSamples.WriteOutAndReadBack<XSSFWorkbook>(wb);
            XSSFSheet moved = (XSSFSheet)reopened.GetSheet("Data");
            XSSFTable movedTable = moved.GetTables()[0];
            ClassicAssert.AreEqual(newRange, movedTable.CellReferences.FormatAsString());
            int row = shiftRows ? 2 : 0;
            int col = shiftRows ? 0 : 2;
            ICell total = moved.GetRow(6 + row).GetCell(2 + col);
            ICell normal = moved.GetRow(3 + row).GetCell(3 + col);
            ICell overridden = moved.GetRow(4 + row).GetCell(3 + col);
            ClassicAssert.AreEqual("SUBTOTAL(109,Sales[Amount])", total.CellFormula);
            ClassicAssert.AreEqual(formula, normal.CellFormula);
            ClassicAssert.AreEqual("7+1", overridden.CellFormula);
            IFormulaEvaluator evaluator = new XSSFFormulaEvaluator(reopened);
            Confirm(evaluator, total, 209);
            Confirm(evaluator, normal, 209);
            Confirm(evaluator, overridden, 8);
        }

        [Test]
        public void TestCopyRowsMovesOnlyRelativeReferences()
        {
            using XSSFWorkbook wb = CreateWorkbookWithTotalsRow("Sales[[#Totals],[Amount]]");
            XSSFSheet other = (XSSFSheet)wb.CreateSheet("Other");
            IRow source = other.CreateRow(0);
            source.CreateCell(0).SetCellValue(5);
            source.CreateCell(1).SetCellFormula("SUM(Sales[Amount])+A1");
            other.CopyRows(0, 0, 1, new CellCopyPolicy());
            other.GetRow(1).GetCell(0).SetCellValue(11);

            using XSSFWorkbook reopened = XSSFTestDataSamples.WriteOutAndReadBack<XSSFWorkbook>(wb);
            ISheet copied = reopened.GetSheet("Other");
            ICell original = copied.GetRow(0).GetCell(1);
            ICell destination = copied.GetRow(1).GetCell(1);
            ClassicAssert.AreEqual("SUM(Sales[Amount])+A1", original.CellFormula);
            ClassicAssert.AreEqual("SUM(Sales[Amount])+A2", destination.CellFormula);
            IFormulaEvaluator evaluator = new XSSFFormulaEvaluator(reopened);
            Confirm(evaluator, original, 125);
            Confirm(evaluator, destination, 131);
        }

        private static void Confirm(IFormulaEvaluator fe, ICell cell, double expectedResult)
        {
            fe.ClearAllCachedResultValues();
            CellValue cv = fe.Evaluate(cell);
            if (cv.CellType != CellType.Numeric)
            {
                Assert.Fail("expected numeric cell type but got " + cv.FormatAsString());
            }
            ClassicAssert.AreEqual(expectedResult, cv.NumberValue, 0.0);
        }

        private static void Confirm(IFormulaEvaluator fe, ICell cell, String expectedResult)
        {
            fe.ClearAllCachedResultValues();
            CellValue cv = fe.Evaluate(cell);
            if (cv.CellType != CellType.String)
            {
                Assert.Fail("expected String cell type but got " + cv.FormatAsString());
            }
            ClassicAssert.AreEqual(expectedResult, cv.StringValue);
        }
    }

}
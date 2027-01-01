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

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using NPOI.SS;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF;
using NPOI.XSSF.UserModel;
using NUnit.Framework;using NUnit.Framework.Legacy;
using TestCases.SS.UserModel;

namespace TestCases.XSSF.UserModel
{

    /**
     * Tests for XSSFRow
     */
    [TestFixture]
    public class TestXSSFRow : BaseTestXRow
    {

        public TestXSSFRow():base(XSSFITestDataProvider.instance)
        {
            
        }

        [Test]
        public void TestCopyRowFrom()
        {
            XSSFWorkbook workbook = new XSSFWorkbook();
            XSSFSheet sheet = workbook.CreateSheet("test") as XSSFSheet;
            XSSFRow srcRow = sheet.CreateRow(0) as XSSFRow;
            srcRow.CreateCell(0).SetCellValue("Hello");
            XSSFRow destRow = sheet.CreateRow(1) as XSSFRow;

            destRow.CopyRowFrom(srcRow, new CellCopyPolicy());
            ClassicAssert.IsNotNull(destRow.GetCell(0));
            ClassicAssert.AreEqual("Hello", destRow.GetCell(0).StringCellValue);

            workbook.Close();
        }
        [Test]
        public void TestCopyRowFromExternalSheet()
        {
            XSSFWorkbook workbook = new XSSFWorkbook();
            ISheet srcSheet = workbook.CreateSheet("src");
            XSSFSheet destSheet = workbook.CreateSheet("dest") as XSSFSheet;
            workbook.CreateSheet("other");

            IRow srcRow = srcSheet.CreateRow(0);
            int col = 0;
            //Test 2D and 3D Ref Ptgs (Pxg for OOXML Workbooks)
            srcRow.CreateCell(col++).CellFormula = ("B5");
            srcRow.CreateCell(col++).CellFormula = ("src!B5");
            srcRow.CreateCell(col++).CellFormula = ("dest!B5");
            srcRow.CreateCell(col++).CellFormula = ("other!B5");

            //Test 2D and 3D Ref Ptgs with absolute row
            srcRow.CreateCell(col++).CellFormula = ("B$5");
            srcRow.CreateCell(col++).CellFormula = ("src!B$5");
            srcRow.CreateCell(col++).CellFormula = ("dest!B$5");
            srcRow.CreateCell(col++).CellFormula = ("other!B$5");

            //Test 2D and 3D Area Ptgs (Pxg for OOXML Workbooks)
            srcRow.CreateCell(col++).CellFormula = ("SUM(B5:D$5)");
            srcRow.CreateCell(col++).CellFormula = ("SUM(src!B5:D$5)");
            srcRow.CreateCell(col++).CellFormula = ("SUM(dest!B5:D$5)");
            srcRow.CreateCell(col++).CellFormula = ("SUM(other!B5:D$5)");
            //////////////////
            XSSFRow destRow = destSheet.CreateRow(1) as XSSFRow;
            destRow.CopyRowFrom(srcRow, new CellCopyPolicy());

            //////////////////

            //Test 2D and 3D Ref Ptgs (Pxg for OOXML Workbooks)
            col = 0;
            ICell cell = destRow.GetCell(col++);
            ClassicAssert.IsNotNull(cell);
            ClassicAssert.AreEqual("B6", cell.CellFormula, "RefPtg");

            cell = destRow.GetCell(col++);
            ClassicAssert.IsNotNull(cell);
            ClassicAssert.AreEqual("src!B6", cell.CellFormula, "Ref3DPtg");

            cell = destRow.GetCell(col++);
            ClassicAssert.IsNotNull(cell);
            ClassicAssert.AreEqual("dest!B6", cell.CellFormula, "Ref3DPtg");

            cell = destRow.GetCell(col++);
            ClassicAssert.IsNotNull(cell);
            ClassicAssert.AreEqual("other!B6", cell.CellFormula, "Ref3DPtg");

            /////////////////////////////////////////////

            //Test 2D and 3D Ref Ptgs with absolute row (Ptg row number shouldn't change)
            cell = destRow.GetCell(col++);
            ClassicAssert.IsNotNull(cell);
            ClassicAssert.AreEqual("B$5", cell.CellFormula, "RefPtg");

            cell = destRow.GetCell(col++);
            ClassicAssert.IsNotNull(cell);
            ClassicAssert.AreEqual("src!B$5", cell.CellFormula, "Ref3DPtg");

            cell = destRow.GetCell(col++);
            ClassicAssert.IsNotNull(cell);
            ClassicAssert.AreEqual("dest!B$5", cell.CellFormula, "Ref3DPtg");

            cell = destRow.GetCell(col++);
            ClassicAssert.IsNotNull(cell);
            ClassicAssert.AreEqual("other!B$5", cell.CellFormula, "Ref3DPtg") ;

            //////////////////////////////////////////

            //Test 2D and 3D Area Ptgs (Pxg for OOXML Workbooks)
            // Note: absolute row changes from last cell to first cell in order
            // to maintain topLeft:bottomRight order
            cell = destRow.GetCell(col++);
            ClassicAssert.IsNotNull(cell);
            ClassicAssert.AreEqual("SUM(B$5:D6)", cell.CellFormula, "Area2DPtg");

            cell = destRow.GetCell(col++);
            ClassicAssert.IsNotNull(cell);
            ClassicAssert.AreEqual("SUM(src!B$5:D6)", cell.CellFormula, "Area3DPtg");

            cell = destRow.GetCell(col++);
            ClassicAssert.IsNotNull(destRow.GetCell(6));
            ClassicAssert.AreEqual( "SUM(dest!B$5:D6)", cell.CellFormula, "Area3DPtg");

            cell = destRow.GetCell(col++);
            ClassicAssert.IsNotNull(destRow.GetCell(7));
            ClassicAssert.AreEqual( "SUM(other!B$5:D6)", cell.CellFormula, "Area3DPtg");

            workbook.Close();
        }
        [Test]
        public void TestCopyRowOverwritesExistingRow()
        {
            XSSFWorkbook workbook = new XSSFWorkbook();
            XSSFSheet sheet1 = workbook.CreateSheet("Sheet1") as XSSFSheet;
            ISheet sheet2 = workbook.CreateSheet("Sheet2");

            IRow srcRow = sheet1.CreateRow(0);
            XSSFRow destRow = sheet1.CreateRow(1) as XSSFRow;
            IRow observerRow = sheet1.CreateRow(2);
            IRow externObserverRow = sheet2.CreateRow(0);

            srcRow.CreateCell(0).SetCellValue("hello");
            srcRow.CreateCell(1).SetCellValue("world");
            destRow.CreateCell(0).SetCellValue(5.0); //A2 -> 5.0
            destRow.CreateCell(1).CellFormula = ("A1"); // B2 -> A1 -> "hello"
            observerRow.CreateCell(0).CellFormula = ("A2"); // A3 -> A2 -> 5.0
            observerRow.CreateCell(1).CellFormula = ("B2"); // B3 -> B2 -> A1 -> "hello"
            externObserverRow.CreateCell(0).CellFormula = ("Sheet1!A2"); //Sheet2!A1 -> Sheet1!A2 -> 5.0

            // overwrite existing destRow with row-copy of srcRow
            destRow.CopyRowFrom(srcRow, new CellCopyPolicy());

            // copyRowFrom should update existing destRow, rather than creating a new row and reassigning the destRow pointer
            // to the new row (and allow the old row to be garbage collected)
            // this is mostly so existing references to rows that are overwritten are updated
            // rather than allowing users to continue updating rows that are no longer part of the sheet

            ClassicAssert.AreSame(srcRow, sheet1.GetRow(0), "existing references to srcRow are still valid");
            ClassicAssert.AreSame(destRow, sheet1.GetRow(1), "existing references to destRow are still valid");
            ClassicAssert.AreSame(observerRow, sheet1.GetRow(2), "existing references to observerRow are still valid");
            ClassicAssert.AreSame(externObserverRow, sheet2.GetRow(0), "existing references to externObserverRow are still valid");

            // Make sure copyRowFrom actually copied row (this is tested elsewhere)
            ClassicAssert.AreEqual(CellType.String, destRow.GetCell(0).CellType);
            ClassicAssert.AreEqual("hello", destRow.GetCell(0).StringCellValue);

            // We don't want #REF! errors if we copy a row that contains cells that are referred to by other cells outside of copied region
            ClassicAssert.AreEqual("A2", observerRow.GetCell(0).CellFormula, "references to overwritten cells are unmodified");
            ClassicAssert.AreEqual("B2", observerRow.GetCell(1).CellFormula, "references to overwritten cells are unmodified");
            ClassicAssert.AreEqual("Sheet1!A2", externObserverRow.GetCell(0).CellFormula, "references to overwritten cells are unmodified");

            workbook.Close();
        }

        [Test]
        public void TestSparseRowCellBounds()
        {
            // Test with cells at distant column indices (sparse row)
            using var workbook = new XSSFWorkbook();
            var sheet = workbook.CreateSheet("test");
            var row = sheet.CreateRow(0);

            row.CreateCell(0).SetCellValue("first");
            row.CreateCell(1000).SetCellValue("distant");

            ClassicAssert.AreEqual(0, row.FirstCellNum);
            ClassicAssert.AreEqual(1001, row.LastCellNum);
            ClassicAssert.AreEqual(2, row.PhysicalNumberOfCells);

            // Add a cell in the middle — bounds should not change
            row.CreateCell(500).SetCellValue("middle");
            ClassicAssert.AreEqual(0, row.FirstCellNum);
            ClassicAssert.AreEqual(1001, row.LastCellNum);
            ClassicAssert.AreEqual(3, row.PhysicalNumberOfCells);

            // Remove the first cell — FirstCellNum should update
            row.RemoveCell(row.GetCell(0));
            ClassicAssert.AreEqual(500, row.FirstCellNum);
            ClassicAssert.AreEqual(1001, row.LastCellNum);
            ClassicAssert.AreEqual(2, row.PhysicalNumberOfCells);

            // Remove the last cell — LastCellNum should update
            row.RemoveCell(row.GetCell(1000));
            ClassicAssert.AreEqual(500, row.FirstCellNum);
            ClassicAssert.AreEqual(501, row.LastCellNum);
            ClassicAssert.AreEqual(1, row.PhysicalNumberOfCells);
        }

        [Test]
        public void TestCellIterationOrderWithSparseColumns()
        {
            // Create cells in reverse order, verify iteration is always column-ascending
            using var workbook = new XSSFWorkbook();
            var sheet = workbook.CreateSheet("test");
            var row = sheet.CreateRow(0);

            row.CreateCell(5000).SetCellValue("E");
            row.CreateCell(100).SetCellValue("B");
            row.CreateCell(10000).SetCellValue("F");
            row.CreateCell(0).SetCellValue("A");
            row.CreateCell(500).SetCellValue("C");
            row.CreateCell(1000).SetCellValue("D");

            // Verify GetEnumerator returns cells in ascending column order
            var cells = new List<ICell>();
            foreach (ICell cell in row)
            {
                cells.Add(cell);
            }

            ClassicAssert.AreEqual(6, cells.Count);
            ClassicAssert.AreEqual(0, cells[0].ColumnIndex);
            ClassicAssert.AreEqual(100, cells[1].ColumnIndex);
            ClassicAssert.AreEqual(500, cells[2].ColumnIndex);
            ClassicAssert.AreEqual(1000, cells[3].ColumnIndex);
            ClassicAssert.AreEqual(5000, cells[4].ColumnIndex);
            ClassicAssert.AreEqual(10000, cells[5].ColumnIndex);

            // Verify .Cells property also returns in column order
            List<ICell> cellsProp = row.Cells;
            ClassicAssert.AreEqual(6, cellsProp.Count);
            for (int i = 0; i < cells.Count; i++)
            {
                ClassicAssert.AreEqual(cells[i].ColumnIndex, cellsProp[i].ColumnIndex);
            }
        }

        [Test]
        public void TestFirstLastCellNumAfterInterleavedAddRemove()
        {
            // Interleaved add/remove operations should always yield correct bounds
            using var workbook = new XSSFWorkbook();
            var sheet = workbook.CreateSheet("test");
            var row = sheet.CreateRow(0);

            ClassicAssert.AreEqual(-1, row.FirstCellNum);
            ClassicAssert.AreEqual(-1, row.LastCellNum);

            // Add cells in non-sequential order
            row.CreateCell(5);
            ClassicAssert.AreEqual(5, row.FirstCellNum);
            ClassicAssert.AreEqual(6, row.LastCellNum);

            row.CreateCell(2);
            ClassicAssert.AreEqual(2, row.FirstCellNum);
            ClassicAssert.AreEqual(6, row.LastCellNum);

            row.CreateCell(8);
            ClassicAssert.AreEqual(2, row.FirstCellNum);
            ClassicAssert.AreEqual(9, row.LastCellNum);

            // Remove the middle cell — bounds unchanged
            row.RemoveCell(row.GetCell(5));
            ClassicAssert.AreEqual(2, row.FirstCellNum);
            ClassicAssert.AreEqual(9, row.LastCellNum);

            // Remove the first cell — FirstCellNum updates
            row.RemoveCell(row.GetCell(2));
            ClassicAssert.AreEqual(8, row.FirstCellNum);
            ClassicAssert.AreEqual(9, row.LastCellNum);

            // Add a new cell that becomes the new first
            row.CreateCell(1);
            ClassicAssert.AreEqual(1, row.FirstCellNum);
            ClassicAssert.AreEqual(9, row.LastCellNum);

            // Remove the last cell — LastCellNum updates
            row.RemoveCell(row.GetCell(8));
            ClassicAssert.AreEqual(1, row.FirstCellNum);
            ClassicAssert.AreEqual(2, row.LastCellNum);

            // Remove all cells
            row.RemoveCell(row.GetCell(1));
            ClassicAssert.AreEqual(-1, row.FirstCellNum);
            ClassicAssert.AreEqual(-1, row.LastCellNum);
        }

        [Test]
        public void TestCellOrderingPersistsAfterSaveAndLoad()
        {
            // Create cells out of order, save, reload, verify order is preserved
            using var workbook = new XSSFWorkbook();
            var sheet = workbook.CreateSheet("test");
            var row = sheet.CreateRow(0);

            row.CreateCell(10).SetCellValue("C");
            row.CreateCell(0).SetCellValue("A");
            row.CreateCell(5).SetCellValue("B");

            ClassicAssert.AreEqual(0, row.FirstCellNum);
            ClassicAssert.AreEqual(11, row.LastCellNum);

            // Save and reload
            using var ms = new MemoryStream();
            workbook.Write(ms, leaveOpen: true);
            ms.Position = 0;

            using var loaded = new XSSFWorkbook(ms);
            var loadedRow = loaded.GetSheetAt(0).GetRow(0);

            // Verify bounds
            ClassicAssert.AreEqual(0, loadedRow.FirstCellNum);
            ClassicAssert.AreEqual(11, loadedRow.LastCellNum);
            ClassicAssert.AreEqual(3, loadedRow.PhysicalNumberOfCells);

            // Verify iteration order
            var cells = loadedRow.Cells;
            ClassicAssert.AreEqual(0, cells[0].ColumnIndex);
            ClassicAssert.AreEqual(5, cells[1].ColumnIndex);
            ClassicAssert.AreEqual(10, cells[2].ColumnIndex);

            // Verify cell values
            ClassicAssert.AreEqual("A", loadedRow.GetCell(0).StringCellValue);
            ClassicAssert.AreEqual("B", loadedRow.GetCell(5).StringCellValue);
            ClassicAssert.AreEqual("C", loadedRow.GetCell(10).StringCellValue);
        }

        [Test]
        public void TestLargeColumnIndex()
        {
            // Excel supports up to column 16383 (XFD)
            using var workbook = new XSSFWorkbook();
            var sheet = workbook.CreateSheet("test");
            var row = sheet.CreateRow(0);

            row.CreateCell(0).SetCellValue("first");
            row.CreateCell(16383).SetCellValue("last");

            ClassicAssert.AreEqual(0, row.FirstCellNum);
            ClassicAssert.AreEqual(16384, row.LastCellNum);
            ClassicAssert.AreEqual(2, row.PhysicalNumberOfCells);

            // Verify both cells are accessible
            ClassicAssert.AreEqual("first", row.GetCell(0).StringCellValue);
            ClassicAssert.AreEqual("last", row.GetCell(16383).StringCellValue);

            // Verify iteration includes both
            var cells = row.Cells;
            ClassicAssert.AreEqual(2, cells.Count);
            ClassicAssert.AreEqual(0, cells[0].ColumnIndex);
            ClassicAssert.AreEqual(16383, cells[1].ColumnIndex);
        }

        /**
         * CreateCell used to add the c element to the row before the column index was validated,
         * so a rejected index left an orphaned cell behind: absent from the object model, but
         * still written to the file. Excel reports such a workbook as corrupt.
         */
        [Test]
        public void TestCreateCellWithInvalidIndexDoesNotLeakCellElement()
        {
            using var workbook = new XSSFWorkbook();
            var sheet = workbook.CreateSheet("test");
            var row = (XSSFRow)sheet.CreateRow(0);
            row.CreateCell(0).SetCellValue("kept");

            int cellsBefore = row.GetCTRow().SizeOfCArray();

            Assert.Throws<ArgumentException>(() => row.CreateCell(-1));
            Assert.Throws<ArgumentException>(
                () => row.CreateCell(SpreadsheetVersion.EXCEL2007.LastColumnIndex + 1));

            // The raw element count is what leaked; PhysicalNumberOfCells cannot see it.
            ClassicAssert.AreEqual(cellsBefore, row.GetCTRow().SizeOfCArray());
            ClassicAssert.AreEqual(1, row.PhysicalNumberOfCells);
        }

        [Test]
        public void TestMoveCell()
        {
            using XSSFWorkbook workbook = new XSSFWorkbook();
            ISheet sheet = workbook.CreateSheet();
            IRow row = sheet.CreateRow(0);
            IRow rowB = sheet.CreateRow(1);
            ICell cellA2 = rowB.CreateCell(0);
            ICell cellB1 = row.CreateCell(1);
            ICell cellC1 = row.CreateCell(2);
            ICell cellD1 = row.CreateCell(3);

            // Occupied target, including the cell's own column
            Assert.Throws<ArgumentException>(() => row.MoveCell(cellB1, 3));
            Assert.Throws<ArgumentException>(() => row.MoveCell(cellB1, 1));
            // Not a cell of this row
            Assert.Throws<ArgumentException>(() => row.MoveCell(cellA2, 5));
            Assert.Throws<ArgumentException>(() => row.MoveCell(null, 5));
            CollectionAssert.AreEqual(new ICell[] { cellB1, cellC1, cellD1 }, row.Cells);

            row.MoveCell(cellB1, 5);
            ClassicAssert.IsNull(row.GetCell(1));
            ClassicAssert.AreSame(cellB1, row.GetCell(5));
            ClassicAssert.AreEqual(5, cellB1.ColumnIndex);
            ClassicAssert.AreEqual("F1", cellB1.Address.FormatAsString());
            ClassicAssert.AreEqual(2, row.FirstCellNum);
            ClassicAssert.AreEqual(6, row.LastCellNum);
            CollectionAssert.AreEqual(new ICell[] { cellC1, cellD1, cellB1 }, row.Cells);

            // The bounds stay right when a cell is created after a move
            row.CreateCell(8);
            ClassicAssert.AreEqual(2, row.FirstCellNum);
            ClassicAssert.AreEqual(9, row.LastCellNum);

            row.MoveCell(row.GetCell(8), 0);
            ClassicAssert.AreEqual(0, row.FirstCellNum);
            ClassicAssert.AreEqual(6, row.LastCellNum);

            // A removed cell no longer belongs to the row, even if its column is in use again
            row.RemoveCell(cellC1);
            Assert.Throws<ArgumentException>(() => row.MoveCell(cellC1, 10));
            ICell newC1 = row.CreateCell(2);
            Assert.Throws<ArgumentException>(() => row.MoveCell(cellC1, 10));
            ClassicAssert.AreSame(newC1, row.GetCell(2));
        }

        [Test]
        public void TestMoveCellOutOfRangeLeavesRowUnchanged()
        {
            using XSSFWorkbook workbook = new XSSFWorkbook();
            IRow row = workbook.CreateSheet().CreateRow(0);
            ICell cell = row.CreateCell(1);
            cell.SetCellValue("kept");
            int lastColumn = SpreadsheetVersion.EXCEL2007.LastColumnIndex;

            Assert.Throws<ArgumentException>(() => row.MoveCell(cell, -1));
            Assert.Throws<ArgumentException>(() => row.MoveCell(cell, lastColumn + 1));
            ClassicAssert.AreSame(cell, row.GetCell(1));
            ClassicAssert.AreEqual("B1", cell.Address.FormatAsString());
            ClassicAssert.AreEqual(1, row.PhysicalNumberOfCells);
            ClassicAssert.AreEqual(1, row.FirstCellNum);
            ClassicAssert.AreEqual(2, row.LastCellNum);

            row.MoveCell(cell, lastColumn);
            ClassicAssert.AreSame(cell, row.GetCell(lastColumn));
            ClassicAssert.AreEqual("kept", cell.StringCellValue);
        }

        [Test]
        public void TestMoveCellKeepsContentAfterSaveAndReload()
        {
            using XSSFWorkbook workbook = new XSSFWorkbook();
            IRow row = workbook.CreateSheet().CreateRow(0);
            ICellStyle style = workbook.CreateCellStyle();
            style.DataFormat = workbook.CreateDataFormat().GetFormat("0.000");

            ICell text = row.CreateCell(0);
            text.SetCellValue("text");
            ICell number = row.CreateCell(1);
            number.SetCellValue(1.5);
            number.CellStyle = style;
            ICell formula = row.CreateCell(2);
            formula.SetCellFormula("B1*2");
            formula.SetCellValue(3.0);
            row.CreateCell(3).SetCellValue(true);

            row.MoveCell(text, 6);
            row.MoveCell(number, 5);
            row.MoveCell(formula, 0);

            AssertMovedContent(row);
            using XSSFWorkbook reloaded = XSSFTestDataSamples.WriteOutAndReadBack(workbook);
            AssertMovedContent(reloaded.GetSheetAt(0).GetRow(0));
        }

        private static void AssertMovedContent(IRow row)
        {
            CollectionAssert.AreEqual(new int[] { 0, 3, 5, 6 }, row.Cells.Select(c => c.ColumnIndex));
            ClassicAssert.AreEqual("B1*2", row.GetCell(0).CellFormula);
            ClassicAssert.AreEqual(3.0, row.GetCell(0).NumericCellValue);
            ClassicAssert.IsTrue(row.GetCell(3).BooleanCellValue);
            ClassicAssert.AreEqual(1.5, row.GetCell(5).NumericCellValue);
            ClassicAssert.AreEqual("0.000", row.GetCell(5).CellStyle.GetDataFormatString());
            ClassicAssert.AreEqual("text", row.GetCell(6).StringCellValue);
        }

        /**
         * The r attribute of a cell is optional. Cells without it are positioned by their order in the
         * file, so the cells next to a moved one need an explicit reference.
         */
        [Test]
        public void TestMoveCellInRowWithoutCellReferences()
        {
            using XSSFWorkbook workbook = new XSSFWorkbook();
            XSSFRow row = (XSSFRow)workbook.CreateSheet().CreateRow(0);
            for (int i = 0; i < 3; i++)
            {
                row.CreateCell(i).SetCellValue(i);
                row.GetCTRow().GetCArray(i).r = null;
            }

            row.MoveCell(row.GetCell(0), 4);

            using XSSFWorkbook reloaded = XSSFTestDataSamples.WriteOutAndReadBack(workbook);
            IRow row2 = reloaded.GetSheetAt(0).GetRow(0);
            CollectionAssert.AreEqual(new int[] { 1, 2, 4 }, row2.Cells.Select(c => c.ColumnIndex));
            CollectionAssert.AreEqual(new double[] { 1, 2, 0 }, row2.Cells.Select(c => c.NumericCellValue));
        }

        [TestCase(1)] // the master cell
        [TestCase(2)] // a cell that only refers to the group
        public void TestMoveSharedFormulaCell(int columnToMove)
        {
            // B3:D3 share a formula, B3 is the master
            using XSSFWorkbook workbook = XSSFTestDataSamples.OpenSampleWorkbook("49872.xlsx");
            IRow row = workbook.GetSheetAt(0).GetRow(2);
            string[] formulas = { "B1+B2", "C1+C2", "D1+D2" };
            CollectionAssert.AreEqual(formulas, new int[] { 1, 2, 3 }.Select(i => row.GetCell(i).CellFormula));
            double value = row.GetCell(columnToMove).NumericCellValue;
            string oldReference = row.GetCell(columnToMove).Address.FormatAsString();
            ClassicAssert.IsTrue(workbook.GetCalculationChain().GetCTCalcChain().c.Exists(c => c.r == oldReference));

            row.MoveCell(row.GetCell(columnToMove), 10);

            ClassicAssert.IsFalse(workbook.GetCalculationChain().GetCTCalcChain().c.Exists(c => c.r == oldReference));
            int[] columns = { 1, 2, 3 };
            columns[columnToMove - 1] = 10;
            CollectionAssert.AreEqual(formulas, columns.Select(i => row.GetCell(i).CellFormula));

            using XSSFWorkbook reloaded = XSSFTestDataSamples.WriteOutAndReadBack(workbook);
            IRow row2 = reloaded.GetSheetAt(0).GetRow(2);
            CollectionAssert.AreEqual(formulas, columns.Select(i => row2.GetCell(i).CellFormula));
            ClassicAssert.AreEqual(value, row2.GetCell(10).NumericCellValue);
            ClassicAssert.IsNull(row2.GetCell(columnToMove));
        }

        [Test]
        public void TestMoveSharedFormulaMasterIntoGapWithCreateMissingCellPolicy()
        {
            // B3:D3 share a formula, B3 is the master
            using XSSFWorkbook workbook = XSSFTestDataSamples.OpenSampleWorkbook("49872.xlsx");
            IRow row = workbook.GetSheetAt(0).GetRow(2);
            row.RemoveCell(row.GetCell(2));
            workbook.MissingCellPolicy = MissingCellPolicy.CREATE_NULL_AS_BLANK;
            ICell master = row.GetCell(1);
            int cellCount = row.PhysicalNumberOfCells;

            row.MoveCell(master, 2);

            ClassicAssert.AreEqual(cellCount, row.PhysicalNumberOfCells);
            ClassicAssert.AreSame(master, row.GetCell(2));
            ClassicAssert.AreEqual("B1+B2", row.GetCell(2).CellFormula);
            ClassicAssert.AreEqual("D1+D2", row.GetCell(3).CellFormula);
        }

        [Test]
        public void TestMoveSharedFormulaMasterWithArrayFormulaInItsRange()
        {
            // B3:D3 share a formula, B3 is the master
            using XSSFWorkbook workbook = XSSFTestDataSamples.OpenSampleWorkbook("49872.xlsx");
            ISheet sheet = workbook.GetSheetAt(0);
            IRow row = sheet.GetRow(2);
            row.RemoveCell(row.GetCell(2));
            row.RemoveCell(row.GetCell(3));
            sheet.SetArrayFormula("C1:D1*2", CellRangeAddress.ValueOf("C3:D3"));

            row.MoveCell(row.GetCell(1), 10);

            ClassicAssert.AreEqual("B1+B2", row.GetCell(10).CellFormula);
            ClassicAssert.AreEqual("C1:D1*2", row.GetCell(3).CellFormula);
        }

        [Test]
        public void TestMoveCellKeepsStyleInheritedFromColumn()
        {
            using XSSFWorkbook workbook = new XSSFWorkbook();
            ISheet sheet = workbook.CreateSheet();
            ICellStyle style = workbook.CreateCellStyle();
            style.DataFormat = workbook.CreateDataFormat().GetFormat("0.000");
            sheet.SetDefaultColumnStyle(1, style);
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(1);
            cell.SetCellValue(1.5);
            ClassicAssert.AreEqual("0.000", cell.CellStyle.GetDataFormatString());

            row.MoveCell(cell, 5);

            ClassicAssert.AreEqual("0.000", cell.CellStyle.GetDataFormatString());
            using XSSFWorkbook reloaded = XSSFTestDataSamples.WriteOutAndReadBack(workbook);
            ClassicAssert.AreEqual("0.000", reloaded.GetSheetAt(0).GetRow(0).GetCell(5).CellStyle.GetDataFormatString());
        }

        [Test]
        public void TestMoveSingleCellArrayFormula()
        {
            using XSSFWorkbook workbook = new XSSFWorkbook();
            ISheet sheet = workbook.CreateSheet();
            sheet.SetArrayFormula("SUM(A2:A3*B2:B3)", CellRangeAddress.ValueOf("C1"));
            IRow row = sheet.GetRow(0);
            ICell cell = row.GetCell(2);
            cell.SetCellValue(7.0);

            row.MoveCell(cell, 4);
            // The old position is an ordinary cell again
            row.CreateCell(2).SetCellValue("plain");

            using XSSFWorkbook reloaded = XSSFTestDataSamples.WriteOutAndReadBack(workbook);
            foreach (IRow r in new IRow[] { row, reloaded.GetSheetAt(0).GetRow(0) })
            {
                ClassicAssert.IsTrue(r.GetCell(4).IsPartOfArrayFormulaGroup);
                ClassicAssert.AreEqual("E1", r.GetCell(4).ArrayFormulaRange.FormatAsString());
                ClassicAssert.AreEqual("SUM(A2:A3*B2:B3)", r.GetCell(4).CellFormula);
                ClassicAssert.AreEqual(7.0, r.GetCell(4).NumericCellValue);
                ClassicAssert.IsFalse(r.GetCell(2).IsPartOfArrayFormulaGroup);
                ClassicAssert.AreEqual("plain", r.GetCell(2).StringCellValue);
            }
        }

        [Test]
        public void TestMoveCellCannotChangePartOfArrayFormula()
        {
            using XSSFWorkbook workbook = new XSSFWorkbook();
            ISheet sheet = workbook.CreateSheet();
            sheet.SetArrayFormula("A2:B2*2", CellRangeAddress.ValueOf("C1:D1"));
            IRow row = sheet.GetRow(0);

            Assert.Throws<InvalidOperationException>(() => row.MoveCell(row.GetCell(2), 5));
            Assert.Throws<InvalidOperationException>(() => row.MoveCell(row.GetCell(3), 5));

            ClassicAssert.IsNull(row.GetCell(5));
            ClassicAssert.AreEqual("A2:B2*2", row.GetCell(2).CellFormula);
            ClassicAssert.AreEqual("C1:D1", row.GetCell(3).ArrayFormulaRange.FormatAsString());
        }

        [Test]
        public void TestMoveCellIntoGapOfArrayFormulaRange()
        {
            using XSSFWorkbook workbook = new XSSFWorkbook();
            ISheet sheet = workbook.CreateSheet();
            sheet.SetArrayFormula("A2:B2*2", CellRangeAddress.ValueOf("C1:D1"));
            // Files may leave out cells of an array formula range
            ((XSSFRow)sheet.GetRow(0)).GetCTRow().c.RemoveAt(1);
            using XSSFWorkbook reloaded = new XSSFWorkbook();
            XSSFSheet sheet2 = (XSSFSheet)reloaded.CreateSheet();
            XSSFRow row = new XSSFRow(((XSSFRow)sheet.GetRow(0)).GetCTRow(), sheet2);
            ICell cell = row.CreateCell(0);
            cell.SetCellValue("kept");

            Assert.Throws<InvalidOperationException>(() => row.MoveCell(cell, 3));

            ClassicAssert.AreSame(cell, row.GetCell(0));
            ClassicAssert.IsNull(row.GetCell(3));
            ClassicAssert.AreEqual("kept", cell.StringCellValue);
        }

    }

}
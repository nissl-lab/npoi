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

using NUnit.Framework;using NUnit.Framework.Legacy;
using TestCases.SS.UserModel;
using NPOI.SS.UserModel;
using NPOI.OpenXmlFormats.Spreadsheet;
using System;
using NPOI.XSSF.Model;
using NPOI.SS.Util;
using NPOI.SS;
using TestCases.HSSF;
using System.Text;
using System.Collections.Generic;
using NPOI.XSSF;
using NPOI.XSSF.UserModel;
using NPOI.SS.Formula;

namespace TestCases.XSSF.UserModel
{

    /**
     * @author Yegor Kozlov
     */
    [TestFixture]
    public class TestXSSFCell : BaseTestXCell
    {

        public TestXSSFCell()
            : base(XSSFITestDataProvider.instance)
        {

        }

        /**
         * Bug 47026: trouble changing cell type when workbook doesn't contain
         * Shared String Table
         */
        [Test]
        public void Test47026_1()
        {
            IWorkbook source = _testDataProvider.OpenSampleWorkbook("47026.xlsm");
            ISheet sheet = source.GetSheetAt(0);
            IRow row = sheet.GetRow(0);
            ICell cell = row.GetCell(0);
            cell.SetCellType(CellType.String);
            cell.SetCellValue("456");
        }

        [Test]
        public void TestSharedStringCachedFormulaResult()
        {
            using (XSSFWorkbook wb = new XSSFWorkbook())
            {
                ISheet sheet = wb.CreateSheet();
                sheet.CreateRow(0).CreateCell(0).SetCellValue("Alice");
                sheet.CreateRow(1).CreateCell(0).SetCellValue("Bob");
                sheet.SetArrayFormula("A1:A2", CellRangeAddress.ValueOf("B1:B2"));
                XSSFCell follower = (XSSFCell)sheet.GetRow(1).GetCell(1);
                follower.GetCTCell().t = ST_CellType.s;
                follower.GetCTCell().v = ((XSSFCell)sheet.GetRow(1).GetCell(0)).GetRawValue();
                XSSFCell noValue = (XSSFCell)sheet.GetRow(0).CreateCell(2);
                noValue.SetCellFormula("A1");
                noValue.GetCTCell().t = ST_CellType.s;
                ClassicAssert.AreEqual("", noValue.StringCellValue);

                using (XSSFWorkbook readBack = XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    XSSFCell cell = (XSSFCell)readBack.GetSheetAt(0).GetRow(1).GetCell(1);
                    ClassicAssert.AreEqual(ST_CellType.s, cell.GetCTCell().t);
                    ClassicAssert.IsNull(cell.GetCTCell().f);
                    ClassicAssert.AreEqual(CellType.Formula, cell.CellType);
                    ClassicAssert.AreEqual(CellType.String, cell.CachedFormulaResultType);
                    ClassicAssert.AreEqual("Bob", cell.StringCellValue);
                    ClassicAssert.AreEqual("Bob", cell.RichStringCellValue.String);

                    XSSFCell empty = (XSSFCell)readBack.GetSheetAt(0).GetRow(0).GetCell(2);
                    ClassicAssert.AreEqual(ST_CellType.s, empty.GetCTCell().t);
                    ClassicAssert.AreEqual("", empty.StringCellValue);
                }
            }
        }

        [Test]
        public void TestSetFormulaClearsInlineString()
        {
            using (XSSFWorkbook wb = (XSSFWorkbook)_testDataProvider.OpenSampleWorkbook("xlsx-jdbc.xlsx"))
            {
                XSSFCell cell = (XSSFCell)wb.GetSheetAt(0).GetRow(1).GetCell(1);
                ClassicAssert.IsTrue(cell.GetCTCell().IsSetIs());
                cell.SetCellFormula("\"bar\"");
                ClassicAssert.IsFalse(cell.GetCTCell().IsSetIs());
                ClassicAssert.AreEqual("", cell.StringCellValue);
            }
        }

        [Test]
        public void Test47026_2()
        {
            IWorkbook source = _testDataProvider.OpenSampleWorkbook("47026.xlsm");
            ISheet sheet = source.GetSheetAt(0);
            IRow row = sheet.GetRow(0);
            ICell cell = row.GetCell(0);
            cell.SetCellFormula(null);
            cell.SetCellValue("456");
        }

        /**
         * Test that we can read inline strings that are expressed directly in the cell defInition
         * instead of implementing the shared string table.
         *
         * Some programs, for example, Microsoft Excel Driver for .xlsx insert inline string
         * instead of using the shared string table. See bug 47206
         */
        [Test]
        public void TestInlineString()
        {
            XSSFWorkbook wb = (XSSFWorkbook)_testDataProvider.OpenSampleWorkbook("xlsx-jdbc.xlsx");
            XSSFSheet sheet = (XSSFSheet)wb.GetSheetAt(0);
            XSSFRow row = (XSSFRow)sheet.GetRow(1);

            XSSFCell cell_0 = (XSSFCell)row.GetCell(0);
            ClassicAssert.AreEqual(ST_CellType.inlineStr, cell_0.GetCTCell().t);
            ClassicAssert.IsTrue(cell_0.GetCTCell().IsSetIs());
            ClassicAssert.AreEqual(cell_0.StringCellValue, "A Very large string in column 1 AAAAAAAAAAAAAAAAAAAAA");

            XSSFCell cell_1 = (XSSFCell)row.GetCell(1);
            ClassicAssert.AreEqual(ST_CellType.inlineStr, cell_1.GetCTCell().t);
            ClassicAssert.IsTrue(cell_1.GetCTCell().IsSetIs());
            ClassicAssert.AreEqual(cell_1.StringCellValue, "foo");

            XSSFCell cell_2 = (XSSFCell)row.GetCell(2);
            ClassicAssert.AreEqual(ST_CellType.inlineStr, cell_2.GetCTCell().t);
            ClassicAssert.IsTrue(cell_2.GetCTCell().IsSetIs());
            ClassicAssert.AreEqual(row.GetCell(2).StringCellValue, "bar");
        }

        /**
         *  Bug 47278 -  xsi:nil attribute for <t> tag caused Excel 2007 to fail to open workbook
         */
        [Test]
        public void Test47278()
        {
            XSSFWorkbook wb = (XSSFWorkbook)_testDataProvider.CreateWorkbook();
            XSSFSheet sheet = (XSSFSheet)wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            SharedStringsTable sst = wb.GetSharedStringSource();
            ClassicAssert.AreEqual(0, sst.Count);

            //case 1. cell.SetCellValue(new XSSFRichTextString((String)null));
            ICell cell_0 = row.CreateCell(0);
            XSSFRichTextString str = new XSSFRichTextString((String)null);
            ClassicAssert.IsNull(str.String);
            cell_0.SetCellValue(str);
            ClassicAssert.AreEqual(0, sst.Count);
            ClassicAssert.AreEqual(CellType.Blank, cell_0.CellType);

            //case 2. cell.SetCellValue((String)null);
            ICell cell_1 = row.CreateCell(1);
            cell_1.SetCellValue((String)null);
            ClassicAssert.AreEqual(0, sst.Count);
            ClassicAssert.AreEqual(CellType.Blank, cell_1.CellType);
        }
        [Test]
        public void TestFormulaString()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            XSSFCell cell = (XSSFCell)wb.CreateSheet().CreateRow(0).CreateCell(0);
            CT_Cell ctCell = cell.GetCTCell(); //low-level bean holding cell's xml

            cell.SetCellFormula("A2");
            ClassicAssert.AreEqual(CellType.Formula, cell.CellType);
            ClassicAssert.AreEqual(cell.CellFormula, "A2");
            //the value is not Set and cell's type='N' which means blank
            ClassicAssert.AreEqual(ST_CellType.n, ctCell.t);

            //set cached formula value
            cell.SetCellValue("t='str'");
            //we are still of 'formula' type
            ClassicAssert.AreEqual(CellType.Formula, cell.CellType);
            ClassicAssert.AreEqual(cell.CellFormula, "A2");
            //cached formula value is Set and cell's type='STR'
            ClassicAssert.AreEqual(ST_CellType.str, ctCell.t);
            ClassicAssert.AreEqual(cell.StringCellValue, "t='str'");

            //now remove the formula, the cached formula result remains
            cell.SetCellFormula(null);
            ClassicAssert.AreEqual(CellType.String, cell.CellType);
            ClassicAssert.AreEqual(ST_CellType.str, ctCell.t);
            //the line below failed prior to fix of Bug #47889
            ClassicAssert.AreEqual(cell.StringCellValue, "t='str'");

            //revert to a blank cell
            cell.SetCellValue((String)null);
            ClassicAssert.AreEqual(CellType.Blank, cell.CellType);
            ClassicAssert.AreEqual(ST_CellType.n, ctCell.t);
            ClassicAssert.AreEqual(cell.StringCellValue, "");

            // check behavior with setCellFormulaValidation
            String invalidFormula = "A", validFormula = "A2";
            FormulaParseException fpe = null;
            // check that default is true
            ClassicAssert.IsTrue(wb.CellFormulaValidation);

            // check that valid formula does not throw exception
            try
            {
                cell.SetCellFormula(validFormula);
            }
            catch (FormulaParseException e)
            {
                fpe = e;
            }
            ClassicAssert.IsNull(fpe);

            // check that invalid formula does throw exception
            try
            {
                cell.SetCellFormula(invalidFormula);
            }
            catch (FormulaParseException e)
            {
                fpe = e;
            }
            ClassicAssert.IsNotNull(fpe);
            fpe = null;

            // set cell formula validation to false
            wb.CellFormulaValidation = false;
            ClassicAssert.IsFalse(wb.CellFormulaValidation);

            // check that neither valid nor invalid formula throw an exception
            try
            {
                cell.SetCellFormula(validFormula);
                cell.SetCellFormula(invalidFormula);
            }
            catch (FormulaParseException e)
            {
                fpe = e;
            }
            ClassicAssert.IsNull(fpe);
        }

        /**
         * Bug 47889: problems when calling XSSFCell.StringCellValue on a workbook Created in Gnumeric
         */
        [Test]
        public void Test47889()
        {
            XSSFWorkbook wb = (XSSFWorkbook)_testDataProvider.OpenSampleWorkbook("47889.xlsx");
            ISheet sh = wb.GetSheetAt(0);

            ICell cell;

            //try a string cell
            cell = sh.GetRow(0).GetCell(0);
            ClassicAssert.AreEqual(CellType.String, cell.CellType);
            ClassicAssert.AreEqual(cell.StringCellValue, "a");
            ClassicAssert.AreEqual(cell.ToString(), "a");
            //Gnumeric produces spreadsheets without styles
            //make sure we return null for that instead of throwing OutOfBounds
            ClassicAssert.AreEqual(null, cell.CellStyle);

            //try a numeric cell
            cell = sh.GetRow(1).GetCell(0);
            ClassicAssert.AreEqual(CellType.Numeric, cell.CellType);
            ClassicAssert.AreEqual(1.0, cell.NumericCellValue);
            ClassicAssert.AreEqual(cell.ToString(), "1");
            //Gnumeric produces spreadsheets without styles
            //make sure we return null for that instead of throwing OutOfBounds
            ClassicAssert.AreEqual(null, cell.CellStyle);
        }

        [Test]
        public void TestIsMergedCell()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(5);
            ICell cell5 = row.CreateCell(5);
            ICell cell6 = row.CreateCell(6);
            ICell cell8 = row.CreateCell(8);

            ClassicAssert.IsFalse(cell5.IsMergedCell);
            ClassicAssert.IsFalse(cell6.IsMergedCell);
            ClassicAssert.IsFalse(cell8.IsMergedCell);

            sheet.AddMergedRegion(new CellRangeAddress(5, 6, 5, 6));   //region with 4 cells

            ClassicAssert.IsTrue(cell5.IsMergedCell);
            ClassicAssert.IsTrue(cell6.IsMergedCell);
            ClassicAssert.IsFalse(cell8.IsMergedCell);

        }
        [Test]
        public void TestMissingRAttribute()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            XSSFSheet sheet = (XSSFSheet)wb.CreateSheet();
            XSSFRow row = (XSSFRow)sheet.CreateRow(0);
            XSSFCell a1 = (XSSFCell)row.CreateCell(0);
            a1.SetCellValue("A1");
            XSSFCell a2 = (XSSFCell)row.CreateCell(1);
            a2.SetCellValue("B1");
            XSSFCell a4 = (XSSFCell)row.CreateCell(4);
            a4.SetCellValue("E1");
            XSSFCell a6 = (XSSFCell)row.CreateCell(5);
            a6.SetCellValue("F1");

            assertCellsWithMissingR(row);

            a2.GetCTCell().unsetR();
            a6.GetCTCell().unsetR();

            assertCellsWithMissingR(row);

            wb = (XSSFWorkbook)_testDataProvider.WriteOutAndReadBack(wb);
            row = (XSSFRow)wb.GetSheetAt(0).GetRow(0);
            assertCellsWithMissingR(row);
        }

        private void assertCellsWithMissingR(XSSFRow row)
        {
            XSSFCell a1 = (XSSFCell)row.GetCell(0);
            ClassicAssert.IsNotNull(a1);
            XSSFCell a2 = (XSSFCell)row.GetCell(1);
            ClassicAssert.IsNotNull(a2);
            XSSFCell a5 = (XSSFCell)row.GetCell(4);
            ClassicAssert.IsNotNull(a5);
            XSSFCell a6 = (XSSFCell)row.GetCell(5);
            ClassicAssert.IsNotNull(a6);

            ClassicAssert.AreEqual(6, row.LastCellNum);
            ClassicAssert.AreEqual(4, row.PhysicalNumberOfCells);

            ClassicAssert.AreEqual(a1.StringCellValue, "A1");
            ClassicAssert.AreEqual(a2.StringCellValue, "B1");
            ClassicAssert.AreEqual(a5.StringCellValue, "E1");
            ClassicAssert.AreEqual(a6.StringCellValue, "F1");

            // even if R attribute is not set,
            // POI is able to re-construct it from column and row indexes
            ClassicAssert.AreEqual(a1.GetReference(), "A1");
            ClassicAssert.AreEqual(a2.GetReference(), "B1");
            ClassicAssert.AreEqual(a5.GetReference(), "E1");
            ClassicAssert.AreEqual(a6.GetReference(), "F1");
        }
        [Test]
        public void TestMissingRAttributeBug54288()
        {
            // workbook with cells missing the R attribute
            XSSFWorkbook wb = (XSSFWorkbook)_testDataProvider.OpenSampleWorkbook("54288.xlsx");
            // same workbook re-saved in Excel 2010, the R attribute is updated for every cell with the right value.
            XSSFWorkbook wbRef = (XSSFWorkbook)_testDataProvider.OpenSampleWorkbook("54288-ref.xlsx");

            XSSFSheet sheet = (XSSFSheet)wb.GetSheetAt(0);
            XSSFSheet sheetRef = (XSSFSheet)wbRef.GetSheetAt(0);
            ClassicAssert.AreEqual(sheetRef.PhysicalNumberOfRows, sheet.PhysicalNumberOfRows);

            // Test idea: iterate over cells in the reference worksheet, they all have the R attribute set.
            // For each cell from the reference sheet find the corresponding cell in the problematic file (with missing R)
            // and assert that POI reads them equally:
            DataFormatter formater = new DataFormatter();
            foreach (IRow r in sheetRef)
            {
                XSSFRow rowRef = (XSSFRow)r;
                XSSFRow row = (XSSFRow)sheet.GetRow(rowRef.RowNum);

                ClassicAssert.AreEqual(rowRef.PhysicalNumberOfCells, row.PhysicalNumberOfCells, "number of cells in row[" + row.RowNum + "]");

                foreach (ICell c in rowRef.Cells)
                {
                    XSSFCell cellRef = (XSSFCell)c;
                    XSSFCell cell = (XSSFCell)row.GetCell(cellRef.ColumnIndex);

                    ClassicAssert.AreEqual(cellRef.ColumnIndex, cell.ColumnIndex);
                    ClassicAssert.AreEqual(cellRef.GetReference(), cell.GetReference());

                    if (!cell.GetCTCell().IsSetR())
                    {
                        ClassicAssert.IsTrue(cellRef.GetCTCell().IsSetR(), "R must e set in cellRef");

                        String valRef = formater.FormatCellValue(cellRef);
                        String val = formater.FormatCellValue(cell);
                        ClassicAssert.AreEqual(valRef, val);
                    }

                }
            }
        }

        [Test]
        public void Test56170()
        {
            IWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("56170.xlsx");
            XSSFSheet sheet = (XSSFSheet)wb.GetSheetAt(0);

            IWorkbook wbRead = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            ICell cell;

            // add some contents to table so that the table will need expansion
            IRow row = sheet.GetRow(0);
            wbRead = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            cell = row.CreateCell(0);
            wbRead = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            cell.SetCellValue("demo1");
            wbRead = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            cell = row.CreateCell(1);
            wbRead = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            cell.SetCellValue("demo2");
            wbRead = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            cell = row.CreateCell(2);
            wbRead = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            cell.SetCellValue("demo3");

            wbRead = XSSFTestDataSamples.WriteOutAndReadBack(wb);

            row = sheet.GetRow(1);
            cell = row.CreateCell(0);
            cell.SetCellValue("demo1");
            cell = row.CreateCell(1);
            cell.SetCellValue("demo2");
            cell = row.CreateCell(2);
            cell.SetCellValue("demo3");

            wbRead = XSSFTestDataSamples.WriteOutAndReadBack(wb);

            // expand table
            XSSFTable table = sheet.GetTables()[0];
            CellReference startRef = table.StartCellReference;
            CellReference endRef = table.EndCellReference;
            table.GetCTTable().@ref = (new CellRangeAddress(startRef.Row, 1, startRef.Col, endRef.Col).FormatAsString());

            wbRead = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            ClassicAssert.IsNotNull(wbRead);

            /*FileOutputStream stream = new FileOutputStream("c:\\temp\\output.xlsx");
            workbook.Write(stream);
            stream.Close();*/
        }

        [Test]
        public void Test56170Reproduce()
        {
            IWorkbook wb = new XSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);

            // by creating Cells out of order we trigger the handling in onDocumentWrite()
            ICell cell1 = row.CreateCell(1);
            ICell cell2 = row.CreateCell(0);

            validateRow(row);

            validateRow(row);

            // once again with removing one cell
            row.RemoveCell(cell1);

            validateRow(row);

            // once again with removing one cell
            row.RemoveCell(cell1);

            // now check again
            validateRow(row);

            // once again with removing one cell
            row.RemoveCell(cell2);

            // now check again
            validateRow(row);
        }

        private void validateRow(IRow row)
        {
            // trigger bug with CArray handling
            ((XSSFRow)row).OnDocumentWrite();

            foreach (ICell cell in row)
            {
                ClassicAssert.IsNotNull(cell.ToString());
            }
        }

        [Test]
        public void TestBug56644ReturnNull()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("56644.xlsx");
            try
            {
                wb.MissingCellPolicy = (MissingCellPolicy.RETURN_BLANK_AS_NULL);
                ISheet sheet = wb.GetSheet("samplelist");
                IRow row = sheet.GetRow(20);
                row.CreateCell(2);
            }
            finally
            {
                wb.Close();
            }
        }

        [Test]
        public void TestBug56644ReturnBlank()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("56644.xlsx");
            try
            {
                wb.MissingCellPolicy = (MissingCellPolicy.RETURN_NULL_AND_BLANK);
                ISheet sheet = wb.GetSheet("samplelist");
                IRow row = sheet.GetRow(20);
                row.CreateCell(2);
            }
            finally
            {
                wb.Close();
            }
        }

        [Test]
        public void TestBug56644CreateBlank()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("56644.xlsx");
            try
            {
                wb.MissingCellPolicy = (MissingCellPolicy.CREATE_NULL_AS_BLANK);
                ISheet sheet = wb.GetSheet("samplelist");
                IRow row = sheet.GetRow(20);
                row.CreateCell(2);
            }
            finally
            {
                wb.Close();
            }
        }
        [Test]
        public void TestEncodingBelowAscii()
        {
            StringBuilder sb = new StringBuilder();
            // test all possible characters
            for (int i = 0; i < char.MaxValue; i++)
            {
                if(i >= '\uD800' || i <= '\uD8FF')
                    continue;
                sb.Append((char)i);
            }

            String strAll = sb.ToString();

            // process in chunks as we have a limit on size of column now
            int pos = 0;
            while (pos < strAll.Length)
            {
                String str = strAll.Substring(pos, Math.Min(strAll.Length, pos + SpreadsheetVersion.EXCEL2007.MaxTextLength)- pos);

                IWorkbook wb = HSSFITestDataProvider.Instance.CreateWorkbook();
                ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);

                IWorkbook xwb = XSSFITestDataProvider.instance.CreateWorkbook();
                ICell xCell = xwb.CreateSheet().CreateRow(0).CreateCell(0);

                IWorkbook swb = SXSSFITestDataProvider.instance.CreateWorkbook();
                ICell sCell = swb.CreateSheet().CreateRow(0).CreateCell(0);

                cell.SetCellValue(str);
                ClassicAssert.AreEqual(str, cell.StringCellValue);
                xCell.SetCellValue(str);
                ClassicAssert.AreEqual(str, xCell.StringCellValue);
                sCell.SetCellValue(str);
                ClassicAssert.AreEqual(str, sCell.StringCellValue);

                IWorkbook wbBack = HSSFITestDataProvider.Instance.WriteOutAndReadBack(wb);
                IWorkbook xwbBack = XSSFITestDataProvider.instance.WriteOutAndReadBack(xwb);
                IWorkbook swbBack = SXSSFITestDataProvider.instance.WriteOutAndReadBack(swb);
                cell = wbBack.GetSheetAt(0).CreateRow(0).CreateCell(0);
                xCell = xwbBack.GetSheetAt(0).CreateRow(0).CreateCell(0);
                sCell = swbBack.GetSheetAt(0).CreateRow(0).CreateCell(0);

                ClassicAssert.AreEqual(cell.StringCellValue, xCell.StringCellValue);
                ClassicAssert.AreEqual(cell.StringCellValue, sCell.StringCellValue);

                pos += SpreadsheetVersion.EXCEL97.MaxTextLength;

                swbBack.Close();
                xwbBack.Close();
                wbBack.Close();
                swb.Close();
                xwb.Close();
                wb.Close();
            }
        }

        private XSSFCell srcCell, destCell; //used for testCopyCellFrom_CellCopyPolicy

        [Test]
        public void TestCopyCellFrom_CellCopyPolicy_default()
        {
            setUp_testCopyCellFrom_CellCopyPolicy();

            // default copy policy
            CellCopyPolicy policy = new CellCopyPolicy();
            destCell.CopyCellFrom(srcCell, policy);

            ClassicAssert.AreEqual(CellType.Formula, destCell.CellType);
            ClassicAssert.AreEqual("2+3", destCell.CellFormula);
            ClassicAssert.AreEqual(srcCell.CellStyle, destCell.CellStyle);
        }

        [Test]
        public void TestCopyCellFrom_CellCopyPolicy_value()
        {
            setUp_testCopyCellFrom_CellCopyPolicy();

            // Paste values only
            CellCopyPolicy policy = new CellCopyPolicy.Builder().CellFormula(false).Build();
            destCell.CopyCellFrom(srcCell, policy);
            ClassicAssert.AreEqual(CellType.Numeric, destCell.CellType);
        }
        [Test]
        public void TestCopyCellFrom_CellCopyPolicy_formulaWithUnregisteredUDF()
        {
            //setUp_testCopyCellFrom_CellCopyPolicy();

            srcCell.CellFormula = ("MYFUNC2(123, $A5, Sheet1!$B7)");

            // Copy formula verbatim (no shifting). This is okay because copyCellFrom is Internal.
            // Users should use higher-level copying functions to row- or column-shift formulas.
            CellCopyPolicy policy = new CellCopyPolicy.Builder().CellFormula(true).Build();
            destCell.CopyCellFrom(srcCell, policy);
            ClassicAssert.AreEqual("MYFUNC2(123, $A5, Sheet1!$B7)", destCell.CellFormula);
        }

        [Test]
        public void TestCopyCellFrom_CellCopyPolicy_style()
        {
            setUp_testCopyCellFrom_CellCopyPolicy();
            srcCell.SetCellValue((String)null);

            // Paste styles only
            CellCopyPolicy policy = new CellCopyPolicy.Builder().CellValue(false).Build();
            destCell.CopyCellFrom(srcCell, policy);
            ClassicAssert.AreEqual(srcCell.CellStyle, destCell.CellStyle);

            // Old cell value should not have been overwritten
            ClassicAssert.AreNotEqual(CellType.Blank, destCell.CellType);
            ClassicAssert.AreEqual(CellType.Boolean, destCell.CellType);
            ClassicAssert.AreEqual(true, destCell.BooleanCellValue);
        }


        [Test]
        public void TestCopyCellFrom_CellCopyPolicy_copyHyperlink()
        {
            setUp_testCopyCellFrom_CellCopyPolicy();
            IWorkbook wb = srcCell.Sheet.Workbook;
            ICreationHelper createHelper = wb.GetCreationHelper();
            srcCell.SetCellValue("URL LINK");
            IHyperlink link = createHelper.CreateHyperlink(HyperlinkType.Url);
            link.Address = ("http://poi.apache.org/");
            srcCell.Hyperlink = (link);
            // Set link cell style (optional)
            ICellStyle hlinkStyle = wb.CreateCellStyle();
            IFont hlinkFont = wb.CreateFont();
            hlinkFont.Underline = FontUnderlineType.Single;
            hlinkFont.Color = (IndexedColors.Blue.Index);
            hlinkStyle.SetFont(hlinkFont);
            srcCell.CellStyle = (hlinkStyle);
            // Copy hyperlink
            CellCopyPolicy policy = new CellCopyPolicy.Builder().CopyHyperlink(true).MergeHyperlink(false).Build();
            destCell.CopyCellFrom(srcCell, policy);
            ClassicAssert.IsNotNull(destCell.Hyperlink);
            ClassicAssert.AreSame(srcCell.Sheet, destCell.Sheet,
                "unit test assumes srcCell and destCell are on the same sheet");
            List<IHyperlink> links = srcCell.Sheet.GetHyperlinkList();
            ClassicAssert.AreEqual(2, links.Count, "number of hyperlinks on sheet");
            ClassicAssert.AreEqual(new CellReference(srcCell).FormatAsString(), (links[(0)] as XSSFHyperlink).CellRef,
                "source hyperlink");
            ClassicAssert.AreEqual(new CellReference(destCell).FormatAsString(), (links[(1)] as XSSFHyperlink).CellRef,
                "destination hyperlink");

            wb.Close();
        }

        [Test]
        public void TestCopyCellFrom_CellCopyPolicy_mergeHyperlink()
        {
            //setUp_testCopyCellFrom_CellCopyPolicy();
            IWorkbook wb = srcCell.Sheet.Workbook;
            ICreationHelper createHelper = wb.GetCreationHelper();
            srcCell.SetCellValue("URL LINK");
            IHyperlink link = createHelper.CreateHyperlink(HyperlinkType.Url);
            link.Address = ("http://poi.apache.org/");
            destCell.Hyperlink = (link);
            // Set link cell style (optional)
            ICellStyle hlinkStyle = wb.CreateCellStyle();
            IFont hlinkFont = wb.CreateFont();
            hlinkFont.Underline = FontUnderlineType.Single;
            hlinkFont.Color = (IndexedColors.Blue.Index);
            hlinkStyle.SetFont(hlinkFont);
            destCell.CellStyle = (hlinkStyle);

            // Pre-condition assumptions. This test is broken if either of these Assert.Fail.
            ClassicAssert.AreSame(srcCell.Sheet, destCell.Sheet,
                "unit test assumes srcCell and destCell are on the same sheet");
            ClassicAssert.IsNull(srcCell.Hyperlink);
            // Merge hyperlink - since srcCell doesn't have a hyperlink, destCell's hyperlink is not overwritten (cleared).
            CellCopyPolicy policy = new CellCopyPolicy.Builder().MergeHyperlink(true).CopyHyperlink(false).Build();
            destCell.CopyCellFrom(srcCell, policy);
            ClassicAssert.IsNull(srcCell.Hyperlink);
            ClassicAssert.IsNotNull(destCell.Hyperlink);
            ClassicAssert.AreSame(link, destCell.Hyperlink);
            List<IHyperlink> links;
            links = srcCell.Sheet.GetHyperlinkList();
            ClassicAssert.AreEqual(1, links.Count, "number of hyperlinks on sheet");
            ClassicAssert.AreEqual(new CellReference(destCell).FormatAsString(), (links[(0)] as XSSFHyperlink).CellRef,
                "source hyperlink");

            // Merge destCell's hyperlink to srcCell. Since destCell does have a hyperlink, this should copy destCell's hyperlink to srcCell.
            srcCell.CopyCellFrom(destCell, policy);
            ClassicAssert.IsNotNull(srcCell.Hyperlink);
            ClassicAssert.IsNotNull(destCell.Hyperlink);

            links = srcCell.Sheet.GetHyperlinkList();
            ClassicAssert.AreEqual(2, links.Count, "number of hyperlinks on sheet");
            ClassicAssert.AreEqual(new CellReference(destCell).FormatAsString(), (links[(0)] as XSSFHyperlink).CellRef,
                "dest hyperlink");
            ClassicAssert.AreEqual(new CellReference(srcCell).FormatAsString(), (links[(1)] as XSSFHyperlink).CellRef,
                "source hyperlink");

            wb.Close();
        }

        private void setUp_testCopyCellFrom_CellCopyPolicy()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            XSSFRow row = wb.CreateSheet().CreateRow(0) as XSSFRow;
            srcCell = row.CreateCell(0) as XSSFCell;
            destCell = row.CreateCell(1) as XSSFCell;

            srcCell.CellFormula = ("2+3");

            ICellStyle style = wb.CreateCellStyle();
            style.BorderTop = BorderStyle.Thick;
            style.FillBackgroundColor = ((short)5);
            srcCell.CellStyle = (style);

            destCell.SetCellValue(true);
        }

        /// <summary>
        /// Bug 61869: updating a shared formula produces an unreadable file.
        /// As in Excel, a cell that is given its own formula leaves its shared formula group: the other
        /// cells keep the formula they had, and the next cell of the group takes over from the master.
        /// </summary>
        [Test]
        public void Test61869()
        {
            using (XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("61869.xlsx"))
            {
                XSSFSheet sheet = wb.GetSheetAt(0) as XSSFSheet;
                XSSFCell c2 = sheet.GetRow(1).GetCell(2) as XSSFCell;
                ClassicAssert.AreEqual("SUM(A2,B2)", c2.CellFormula);
                ClassicAssert.AreEqual(ST_CellFormulaType.shared, c2.GetCTCell().f.t);
                ClassicAssert.AreEqual(0, c2.GetCTCell().f.si);
                ClassicAssert.AreEqual("C2:C3", c2.GetCTCell().f.@ref);
                XSSFCell c3 = sheet.GetRow(2).GetCell(2) as XSSFCell;
                ClassicAssert.AreEqual(ST_CellFormulaType.shared, c3.GetCTCell().f.t);
                ClassicAssert.AreEqual(0, c3.GetCTCell().f.si);
                ClassicAssert.AreEqual("SUM(A3,B3)", c3.CellFormula);

                ClassicAssert.AreEqual("SUM(A2,B2)", sheet.GetSharedFormula(0).Value);

                c2.SetCellFormula("SUM(A2:B2)");
                ClassicAssert.AreEqual("SUM(A2:B2)", c2.CellFormula);
                ClassicAssert.AreEqual(ST_CellFormulaType.normal, c2.GetCTCell().f.t);
                ClassicAssert.IsFalse(c2.GetCTCell().f.isSetRef());

                ClassicAssert.AreEqual("SUM(A3,B3)", c3.CellFormula);
                ClassicAssert.AreEqual(ST_CellFormulaType.shared, c3.GetCTCell().f.t); // c3 becomes the master formula
                ClassicAssert.AreEqual(0, c3.GetCTCell().f.si);
                ClassicAssert.AreEqual("C3", c3.GetCTCell().f.@ref);
                ClassicAssert.AreEqual("SUM(A3,B3)", sheet.GetSharedFormula(0).Value);

                using (XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    XSSFSheet sheet2 = wb2.GetSheetAt(0) as XSSFSheet;
                    ClassicAssert.AreEqual("SUM(A2:B2)", sheet2.GetRow(1).GetCell(2).CellFormula);
                    ClassicAssert.AreEqual("SUM(A3,B3)", sheet2.GetRow(2).GetCell(2).CellFormula);
                    ClassicAssert.AreEqual("SUM(A3,B3)", sheet2.GetSharedFormula(0).Value);
                }

                // c3 is the only cell left in the group
                c3.SetCellFormula("SUM(A3:B3)");
                ClassicAssert.AreEqual("SUM(A3:B3)", c3.CellFormula);
                ClassicAssert.AreEqual(ST_CellFormulaType.normal, c3.GetCTCell().f.t);
                ClassicAssert.IsFalse(c3.GetCTCell().f.isSetRef());
                ClassicAssert.AreEqual("SUM(A2:B2)", c2.CellFormula);
            }
        }

        [Test]
        public void TestSetCellFormulaOnSharedFormulaFollower()
        {
            using (XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("testSharedFormulasRangeSetBlankBug.xlsx"))
            {
                XSSFSheet sheet = wb.GetSheetAt(0) as XSSFSheet;
                XSSFCell g3 = sheet.GetRow(2).GetCell(6) as XSSFCell;
                XSSFCell g5 = sheet.GetRow(4).GetCell(6) as XSSFCell;
                ClassicAssert.AreEqual("G3:G10", g3.GetCTCell().f.@ref);
                ClassicAssert.AreEqual(1, g5.GetCTCell().f.si);
                ClassicAssert.AreEqual("CONCATENATE(A5,$E5,\" \",$F$24)", g5.CellFormula);

                g5.SetCellFormula("UPPER(A5)");
                ClassicAssert.AreEqual("UPPER(A5)", g5.CellFormula);
                ClassicAssert.AreEqual(ST_CellFormulaType.normal, g5.GetCTCell().f.t);
                ClassicAssert.AreEqual(0, g5.GetCTCell().f.si);

                ClassicAssert.AreEqual("G3:G10", g3.GetCTCell().f.@ref);
                ClassicAssert.AreEqual("G3:G10", sheet.GetSharedFormula(1).@ref);

                using (XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    foreach (ISheet s in new ISheet[] { sheet, wb2.GetSheetAt(0) })
                    {
                        ClassicAssert.AreEqual("CONCATENATE(A3,$E3,\" \",$F$24)", s.GetRow(2).GetCell(6).CellFormula);
                        ClassicAssert.AreEqual("CONCATENATE(A4,$E4,\" \",$F$24)", s.GetRow(3).GetCell(6).CellFormula);
                        ClassicAssert.AreEqual("UPPER(A5)", s.GetRow(4).GetCell(6).CellFormula);
                        ClassicAssert.AreEqual("CONCATENATE(A6,$E6,\" \",$F$24)", s.GetRow(5).GetCell(6).CellFormula);
                        ClassicAssert.AreEqual("CONCATENATE(A10,$E10,\" \",$F$24)", s.GetRow(9).GetCell(6).CellFormula);
                    }
                }
            }
        }

        [Test]
        public void TestSetCellFormulaOnSharedFormulaMasterOfMultiColumnRange()
        {
            using (XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("testSharedFormulasRangeSetBlankBug.xlsx"))
            {
                XSSFSheet sheet = wb.GetSheetAt(0) as XSSFSheet;
                XSSFCell h2 = sheet.GetRow(1).GetCell(7) as XSSFCell;
                ClassicAssert.AreEqual("H2:J17", h2.GetCTCell().f.@ref);

                h2.SetCellFormula("UPPER(B2)");
                ClassicAssert.AreEqual(ST_CellFormulaType.normal, h2.GetCTCell().f.t);

                using (XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    foreach (ISheet s in new ISheet[] { sheet, wb2.GetSheetAt(0) })
                    {
                        ClassicAssert.AreEqual("UPPER(B2)", s.GetRow(1).GetCell(7).CellFormula);
                        ClassicAssert.AreEqual("CONCATENATE(C2,$E2,\" \",$F$24)", s.GetRow(1).GetCell(8).CellFormula);
                        ClassicAssert.AreEqual("CONCATENATE(D2,$E2,\" \",$F$24)", s.GetRow(1).GetCell(9).CellFormula);
                        ClassicAssert.AreEqual("CONCATENATE(B3,$E3,\" \",$F$24)", s.GetRow(2).GetCell(7).CellFormula);
                        ClassicAssert.AreEqual("CONCATENATE(C17,$E17,\" \",$F$24)", s.GetRow(16).GetCell(8).CellFormula);
                    }
                }
            }
        }

        [Test]
        public void TestSetArrayFormulaOnSharedFormulaMaster()
        {
            using (XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("61869.xlsx"))
            {
                XSSFSheet sheet = wb.GetSheetAt(0) as XSSFSheet;
                XSSFCell c2 = sheet.GetRow(1).GetCell(2) as XSSFCell;
                sheet.SetArrayFormula("SUM(A2:B2*2)", CellRangeAddress.ValueOf("C2"));

                ClassicAssert.AreEqual("SUM(A2:B2*2)", c2.CellFormula);
                ClassicAssert.AreEqual(ST_CellFormulaType.array, c2.GetCTCell().f.t);
                ClassicAssert.AreEqual("C2", c2.GetCTCell().f.@ref);
                ClassicAssert.AreEqual("SUM(A3,B3)", sheet.GetRow(2).GetCell(2).CellFormula);
            }
        }

        [Test]
        public void TestSetInvalidCellFormulaKeepsSharedFormula()
        {
            using (XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("61869.xlsx"))
            {
                XSSFSheet sheet = wb.GetSheetAt(0) as XSSFSheet;
                XSSFCell c2 = sheet.GetRow(1).GetCell(2) as XSSFCell;

                Assert.Throws<FormulaParseException>(() => c2.SetCellFormula("SUM(A2"));

                ClassicAssert.AreEqual("SUM(A2,B2)", c2.CellFormula);
                ClassicAssert.AreEqual("C2:C3", c2.GetCTCell().f.@ref);
                ClassicAssert.AreEqual("SUM(A3,B3)", sheet.GetRow(2).GetCell(2).CellFormula);
            }
        }

        [Test]
        public void TestOverwriteInlineStringWithNewValues()
        {
            using (XSSFWorkbook wb = (XSSFWorkbook)_testDataProvider.OpenSampleWorkbook("xlsx-jdbc.xlsx"))
            {
                XSSFSheet sheet = (XSSFSheet)wb.GetSheetAt(0);
                XSSFRow row = (XSSFRow)sheet.GetRow(1);

                XSSFCell stringCell = (XSSFCell)row.GetCell(0);
                ClassicAssert.IsTrue(stringCell.GetCTCell().IsSetIs());
                stringCell.SetCellValue("updated");
                ClassicAssert.IsFalse(stringCell.GetCTCell().IsSetIs());
                ClassicAssert.AreEqual(ST_CellType.s, stringCell.GetCTCell().t);
                ClassicAssert.AreEqual("updated", stringCell.StringCellValue);

                XSSFCell numericCell = (XSSFCell)row.GetCell(1);
                ClassicAssert.IsTrue(numericCell.GetCTCell().IsSetIs());
                numericCell.SetCellValue(123.5);
                ClassicAssert.IsFalse(numericCell.GetCTCell().IsSetIs());
                ClassicAssert.AreEqual(CellType.Numeric, numericCell.CellType);
                ClassicAssert.AreEqual(123.5, numericCell.NumericCellValue);

                XSSFCell boolCell = (XSSFCell)row.GetCell(2);
                ClassicAssert.IsTrue(boolCell.GetCTCell().IsSetIs());
                boolCell.SetCellValue(true);
                ClassicAssert.IsFalse(boolCell.GetCTCell().IsSetIs());
                ClassicAssert.AreEqual(CellType.Boolean, boolCell.CellType);
                ClassicAssert.IsTrue(boolCell.BooleanCellValue);

                XSSFCell dateCell = (XSSFCell)sheet.CreateRow(2).CreateCell(0);
                dateCell.GetCTCell().t = ST_CellType.inlineStr;
                CT_Rst dateIs = new CT_Rst();
                dateIs.t = "old date text";
                dateCell.GetCTCell().@is = dateIs;
                DateTime date = new DateTime(2026, 5, 10);
                dateCell.SetCellValue(date);
                ClassicAssert.IsFalse(dateCell.GetCTCell().IsSetIs());
                ClassicAssert.AreEqual(date, dateCell.DateCellValue);

                XSSFCell errorCell = (XSSFCell)sheet.GetRow(2).CreateCell(1);
                errorCell.GetCTCell().t = ST_CellType.inlineStr;
                CT_Rst errorIs = new CT_Rst();
                errorIs.t = "old error text";
                errorCell.GetCTCell().@is = errorIs;
                errorCell.SetCellErrorValue(FormulaError.DIV0);
                ClassicAssert.IsFalse(errorCell.GetCTCell().IsSetIs());
                ClassicAssert.AreEqual(FormulaError.DIV0.String, errorCell.ErrorCellString);

                using (XSSFWorkbook roundTrip = XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    XSSFSheet rtSheet = (XSSFSheet)roundTrip.GetSheetAt(0);
                    XSSFRow rtRow = (XSSFRow)rtSheet.GetRow(1);
                    XSSFCell rtString = (XSSFCell)rtRow.GetCell(0);
                    XSSFCell rtNumeric = (XSSFCell)rtRow.GetCell(1);
                    XSSFCell rtBool = (XSSFCell)rtRow.GetCell(2);
                    XSSFCell rtDate = (XSSFCell)rtSheet.GetRow(2).GetCell(0);
                    XSSFCell rtError = (XSSFCell)rtSheet.GetRow(2).GetCell(1);

                    ClassicAssert.IsFalse(rtString.GetCTCell().IsSetIs());
                    ClassicAssert.AreEqual("updated", rtString.StringCellValue);
                    ClassicAssert.IsFalse(rtNumeric.GetCTCell().IsSetIs());
                    ClassicAssert.AreEqual(123.5, rtNumeric.NumericCellValue);
                    ClassicAssert.IsFalse(rtBool.GetCTCell().IsSetIs());
                    ClassicAssert.IsTrue(rtBool.BooleanCellValue);
                    ClassicAssert.IsFalse(rtDate.GetCTCell().IsSetIs());
                    ClassicAssert.AreEqual(date, rtDate.DateCellValue);
                    ClassicAssert.IsFalse(rtError.GetCTCell().IsSetIs());
                    ClassicAssert.AreEqual(FormulaError.DIV0.String, rtError.ErrorCellString);
                }
            }
        }
    }

}
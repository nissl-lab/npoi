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

namespace TestCases.XSSF
{
    using System;
    using System.Collections.Generic;
    using System.IO;
    using NPOI.SS.UserModel;
    using NPOI.Util;
    using NPOI.XSSF;
    using NPOI.XSSF.UserModel;
    using NUnit.Framework;using NUnit.Framework.Legacy;
    using TestCases.HSSF;
    using TestCases.SS.UserModel;

    [TestFixture]
    public class TestXSSFCloneSheet : BaseTestCloneSheet
    {
        public TestXSSFCloneSheet()
            : base(HSSFITestDataProvider.Instance)
        {
        }

        private static String OTHER_SHEET_NAME = "Another";
        private static String VALID_SHEET_NAME = "Sheet01";
        private XSSFWorkbook wb;

        [SetUp]
        public void SetUp() {
            wb = new XSSFWorkbook();
            wb.CreateSheet(VALID_SHEET_NAME);
        }

        [Test]
        public void TestCloneSheetIntStringValidName() {
            ISheet cloned = wb.CloneSheet(0, OTHER_SHEET_NAME);
            ClassicAssert.AreEqual(OTHER_SHEET_NAME, cloned.SheetName);
            ClassicAssert.AreEqual(2, wb.NumberOfSheets);
        }

        [Test]
        public void TestCloneSheetIntStringInvalidName() {
            try {
                wb.CloneSheet(0, VALID_SHEET_NAME);
                Assert.Fail("Should fail");
            } catch (ArgumentException) {
                // expected here
            }
            ClassicAssert.AreEqual(1, wb.NumberOfSheets);
        }

        [Test]
        public void TestCloneSheetWithNewHyperlink()
        {
            using (XSSFWorkbook wb = new XSSFWorkbook())
            {
                ICell cell = wb.CreateSheet("Links").CreateRow(0).CreateCell(0);
                IHyperlink link = wb.GetCreationHelper().CreateHyperlink(HyperlinkType.Url);
                link.Address = "https://example.org/";
                cell.Hyperlink = link;

                ISheet cloned = wb.CloneSheet(0);
                ClassicAssert.AreEqual("https://example.org/", cloned.GetRow(0).GetCell(0).Hyperlink.Address);

                using (XSSFWorkbook wbBack = (XSSFWorkbook)XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    for (int i = 0; i < 2; i++)
                    {
                        IHyperlink back = wbBack.GetSheetAt(i).GetRow(0).GetCell(0).Hyperlink;
                        ClassicAssert.AreEqual("https://example.org/", back.Address, "sheet " + i);
                    }
                }
            }
        }

        [Test]
        public void TestCloneSheetWithReadAndNewHyperlinks()
        {
            using (XSSFWorkbook wb = new XSSFWorkbook())
            {
                ISheet sheet = wb.CreateSheet("Links");
                IHyperlink first = wb.GetCreationHelper().CreateHyperlink(HyperlinkType.Url);
                first.Address = "https://example.org/read";
                sheet.CreateRow(0).CreateCell(0).Hyperlink = first;

                using (XSSFWorkbook read = (XSSFWorkbook)XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    IHyperlink added = read.GetCreationHelper().CreateHyperlink(HyperlinkType.Email);
                    added.Address = "mailto:dev@example.org";
                    read.GetSheetAt(0).CreateRow(1).CreateCell(0).Hyperlink = added;

                    read.CloneSheet(0);

                    using (XSSFWorkbook wbBack = (XSSFWorkbook)XSSFTestDataSamples.WriteOutAndReadBack(read))
                    {
                        for (int i = 0; i < 2; i++)
                        {
                            ISheet back = wbBack.GetSheetAt(i);
                            ClassicAssert.AreEqual("https://example.org/read", back.GetRow(0).GetCell(0).Hyperlink.Address, "sheet " + i);
                            ClassicAssert.AreEqual("mailto:dev@example.org", back.GetRow(1).GetCell(0).Hyperlink.Address, "sheet " + i);
                        }
                    }
                }
            }
        }

        [Test]
        public void Test60512()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("60512.xlsm");

            ClassicAssert.AreEqual(1, wb.NumberOfSheets);
            ISheet sheet = wb.CloneSheet(0);
            ClassicAssert.IsNotNull(sheet);
            ClassicAssert.AreEqual(2, wb.NumberOfSheets);


            IWorkbook wbBack = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            ClassicAssert.IsNotNull(wbBack);
            wbBack.Close();

            wb.Close();
        }
    
        [Test]
        public void TestCloneSheetGivesTheCopyItsOwnTable()
        {
            using (XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("ExcelTables.xlsx"))
            {
                wb.CloneSheet(0);
                using (XSSFWorkbook wbBack = (XSSFWorkbook)XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    XSSFTable original = ((XSSFSheet)wbBack.GetSheetAt(0)).GetTables()[0];
                    List<XSSFTable> clonedTables = ((XSSFSheet)wbBack.GetSheetAt(1)).GetTables();
                    ClassicAssert.AreEqual(1, clonedTables.Count, "the cloned sheet keeps its table");
                    XSSFTable copy = clonedTables[0];

                    ClassicAssert.AreNotEqual(original.GetPackagePart().PartName.Name,
                        copy.GetPackagePart().PartName.Name, "the copy must have its own table part");
                    ClassicAssert.AreNotEqual(original.GetCTTable().id, copy.GetCTTable().id,
                        "table ids must be unique in the workbook");
                    ClassicAssert.AreNotEqual(original.Name, copy.Name, "table names must be unique in the workbook");
                    ClassicAssert.AreNotEqual(original.DisplayName, copy.DisplayName,
                        "display names must be unique in the workbook");

                    ClassicAssert.AreEqual("TableName", original.Name, "the source table keeps its name");
                    ClassicAssert.AreEqual("TableName2", copy.Name, "the copy is named after the source table");
                    ClassicAssert.AreEqual("G1:I4", copy.GetCTTable().@ref, "the copy covers the same range");
                    ClassicAssert.AreEqual("TableStyleLight1", copy.StyleName, "the copy keeps the style");
                    ClassicAssert.AreEqual(3, copy.GetCTTable().tableColumns.count, "the copy keeps the columns");
                    ClassicAssert.AreEqual("INT(H2/10)",
                        copy.GetCTTable().tableColumns.tableColumn[2].calculatedColumnFormula.Value,
                        "the copy keeps the calculated column formula");
                }
            }
        }
            [Test]
        public void TestCloneSheetPointsTheTableFormulasAtTheCopy()
        {
            using (XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("ExcelTables.xlsx"))
            {
                XSSFSheet sheet = (XSSFSheet)wb.GetSheetAt(0);
                XSSFTable table = sheet.GetTables()[0];
                string thisRow = "INT(TableName[[#This Row],[Age]]/10)";
                table.GetCTTable().tableColumns.tableColumn[2].calculatedColumnFormula.Value = thisRow;
                sheet.GetRow(1).GetCell(8).SetCellFormula(thisRow);
                IRow outside = sheet.GetRow(1);
                outside.CreateCell(10).SetCellFormula("SUM(TableName[Age])");

                wb.CloneSheet(0);
                using (XSSFWorkbook wbBack = (XSSFWorkbook)XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    XSSFSheet clone = (XSSFSheet)wbBack.GetSheetAt(1);
                    XSSFTable copy = clone.GetTables()[0];
                    string expected = "INT(TableName2[[#This Row],[Age]]/10)";
                    ClassicAssert.AreEqual(expected,
                        copy.GetCTTable().tableColumns.tableColumn[2].calculatedColumnFormula.Value,
                        "the calculated column of the copy refers to the copy");
                    ClassicAssert.AreEqual(expected, clone.GetRow(1).GetCell(8).CellFormula,
                        "cells inside the copied table refer to the copy");
                    ClassicAssert.AreEqual("SUM(TableName[Age])", clone.GetRow(1).GetCell(10).CellFormula,
                        "cells outside the table are left alone");
                    ClassicAssert.AreEqual(thisRow, wbBack.GetSheetAt(0).GetRow(1).GetCell(8).CellFormula,
                        "the source sheet is unchanged");
                }
            }
        }
            [Test]
        public void TestCloneSheetWhenTablePartNumbersHaveAGap()
        {
            using (XSSFWorkbook wb = new XSSFWorkbook())
            {
                XSSFSheet sheet = (XSSFSheet)wb.CreateSheet("Data");
                XSSFTable first = sheet.CreateTable();
                first.Name = "First";
                first.DisplayName = "First";
                XSSFTable second = sheet.CreateTable();
                second.Name = "Second";
                second.DisplayName = "Second";
                second.GetCTTable().@ref = "A1:B2";
                sheet.RemoveTable(first);

                wb.CloneSheet(0);
                using (XSSFWorkbook wbBack = (XSSFWorkbook)XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    XSSFTable original = ((XSSFSheet)wbBack.GetSheetAt(0)).GetTables()[0];
                    XSSFTable copy = ((XSSFSheet)wbBack.GetSheetAt(1)).GetTables()[0];
                    ClassicAssert.AreEqual("Second", original.Name, "the source table is unchanged");
                    ClassicAssert.AreEqual("Second2", copy.Name, "the copy gets its own name");
                    ClassicAssert.AreNotEqual(original.GetPackagePart().PartName.Name,
                        copy.GetPackagePart().PartName.Name, "the copy must have its own table part");
                }
            }
        }

        [Test]
        public void TestCloneSheetAvoidsExistingDisplayNameCollision()
        {
            using (XSSFWorkbook wb = new XSSFWorkbook())
            {
                XSSFSheet sheet1 = (XSSFSheet)wb.CreateSheet("Data");
                XSSFTable t1 = sheet1.CreateTable();
                t1.Name = "Sales";
                t1.DisplayName = "Sales";
                t1.GetCTTable().@ref = "A1:B2";

                XSSFSheet sheet2 = (XSSFSheet)wb.CreateSheet("Other");
                XSSFTable t2 = sheet2.CreateTable();
                t2.Name = "OtherTable";
                t2.DisplayName = "Sales2";
                t2.GetCTTable().@ref = "A1:B2";

                wb.CloneSheet(0);
                using (XSSFWorkbook wbBack = (XSSFWorkbook)XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    XSSFTable copy = ((XSSFSheet)wbBack.GetSheetAt(2)).GetTables()[0];
                    ClassicAssert.AreEqual("Sales3", copy.Name, "the copy skips a name already used as a DisplayName");
                    ClassicAssert.AreEqual("Sales3", copy.DisplayName, "the copy display name is unique");
                }
            }
        }

        [Test]
        public void TestCloneSheetPreservesStringLiteralsInTableFormulas()
        {
            using (XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("ExcelTables.xlsx"))
            {
                XSSFSheet sheet = (XSSFSheet)wb.GetSheetAt(0);
                string literalOnly = "\"TableName[Age]\"";
                string mixed = "\"\"\"TableName[Age]\"\"\"&TableName[Age]";
                sheet.GetRow(1).GetCell(8).SetCellFormula(literalOnly);
                sheet.GetRow(2).GetCell(8).SetCellFormula(mixed);

                wb.CloneSheet(0);
                using (XSSFWorkbook wbBack = (XSSFWorkbook)XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    XSSFSheet clone = (XSSFSheet)wbBack.GetSheetAt(1);
                    ClassicAssert.AreEqual(literalOnly, clone.GetRow(1).GetCell(8).CellFormula,
                        "string literals containing the old table name are not rewritten");
                    ClassicAssert.AreEqual("\"\"\"TableName[Age]\"\"\"&TableName2[Age]",
                        clone.GetRow(2).GetCell(8).CellFormula,
                        "structured references outside string literals are retargeted");
                }
            }
        }

        [Test]
        public void TestCloneSheetWithTableMissingRef()
        {
            using (XSSFWorkbook wb = new XSSFWorkbook())
            {
                XSSFSheet sheet = (XSSFSheet)wb.CreateSheet("Data");
                XSSFTable table = sheet.CreateTable();
                table.Name = "Sales";
                table.DisplayName = "Sales";
                var col = table.GetCTTable().AddNewTableColumns().AddNewTableColumn();
                col.id = 1;
                col.name = "Total";
                col.calculatedColumnFormula = new NPOI.OpenXmlFormats.Spreadsheet.CT_TableFormula { Value = "Sales[Amount]*2" };

                XSSFSheet clone = (XSSFSheet)wb.CloneSheet(0);
                XSSFTable copy = clone.GetTables()[0];
                ClassicAssert.AreEqual("Sales2", copy.Name, "cloned table without ref gets a unique name");
                ClassicAssert.AreEqual("Sales2[Amount]*2",
                    copy.GetCTTable().tableColumns.tableColumn[0].calculatedColumnFormula.Value,
                    "calculated column formula is still retargeted when ref is unset");
            }
        }

        [Test]
        public void TestCloneSheetRetargetsStructuredRefUsingDisplayName()
        {
            using (XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("ExcelTables.xlsx"))
            {
                XSSFSheet sheet = (XSSFSheet)wb.GetSheetAt(0);
                XSSFTable table = sheet.GetTables()[0];
                table.Name = "InternalName";
                table.DisplayName = "ShownName";
                ((XSSFCell)sheet.GetRow(1).GetCell(8)).GetCTCell().f =
                    new NPOI.OpenXmlFormats.Spreadsheet.CT_CellFormula { Value = "ShownName[Age]+1" };
                table.GetCTTable().tableColumns.tableColumn[0].calculatedColumnFormula =
                    new NPOI.OpenXmlFormats.Spreadsheet.CT_TableFormula { Value = "ShownName[Age]*2" };

                wb.CloneSheet(0);
                using (XSSFWorkbook wbBack = (XSSFWorkbook)XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    XSSFSheet clone = (XSSFSheet)wbBack.GetSheetAt(1);
                    XSSFTable copy = clone.GetTables()[0];
                    ClassicAssert.AreEqual(copy.DisplayName + "[Age]+1",
                        clone.GetRow(1).GetCell(8).CellFormula,
                        "cell structured reference using DisplayName is retargeted to the cloned table's DisplayName");
                    ClassicAssert.AreEqual(copy.DisplayName + "[Age]*2",
                        copy.GetCTTable().tableColumns.tableColumn[0].calculatedColumnFormula.Value,
                        "calculated column formula using DisplayName is retargeted to the cloned table's DisplayName");
                }
            }
        }
    }

}

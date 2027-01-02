/*
 *  ====================================================================
 *    Licensed to the Apache Software Foundation (ASF) under one or more
 *    contributor license agreements.  See the NOTICE file distributed with
 *    this work for Additional information regarding copyright ownership.
 *    The ASF licenses this file to You under the Apache License, Version 2.0
 *    (the "License"); you may not use this file except in compliance with
 *    the License.  You may obtain a copy of the License at
 *
 *        http://www.apache.org/licenses/LICENSE-2.0
 *
 *    Unless required by applicable law or agreed to in writing, software
 *    distributed under the License is distributed on an "AS IS" BASIS,
 *    WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 *    See the License for the specific language governing permissions and
 *    limitations under the License.
 * ====================================================================
 */

namespace TestCases.XSSF.Streaming
{
    using NPOI.SS.UserModel;
    using NPOI.Util;
    using NPOI.XSSF;
    using NPOI.XSSF.Streaming;
    using NPOI.XSSF.UserModel;
    using NUnit.Framework;using NUnit.Framework.Legacy;
    using System;
    using TestCases.SS.UserModel;

    [TestFixture]
    public class TestSXSSFSheet : BaseTestXSheet
    {

        public TestSXSSFSheet()
            : base(SXSSFITestDataProvider.instance)
        {
            
        }


        [TearDown]
        public void TearDown() {
            //SXSSFITestDataProvider.instance.Cleanup();
        }

        protected override void TrackColumnsForAutoSizingIfSXSSF(ISheet sheet)
        {
            SXSSFSheet sxSheet = (SXSSFSheet)sheet;
            sxSheet.TrackAllColumnsForAutoSizing();
        }

        /**
         * cloning of sheets is not supported in SXSSF
         */

        [Test]
        public override void CloneSheet() {
            //thrown.Expect(typeof(Exception));
            //thrown.ExpectMessage("NotImplemented");
            Assert.Throws<RuntimeException>(() => {
                base.CloneSheet();
            });
            
        }


        [Test]
        public override void CloneSheetMultipleTimes() {
            //thrown.Expect(typeof(Exception));
            //thrown.ExpectMessage("NotImplemented");
            Assert.Throws<RuntimeException>(() => {
                base.CloneSheetMultipleTimes();
            });
        }

        /**
         * Shifting rows is not supported in SXSSF
         */

        [Test]
        public override void ShiftMerged() {
            //thrown.Expect(typeof(Exception));
            //thrown.ExpectMessage("NotImplemented");
            
            Assert.Throws<NotImplementedException>(() => {
                base.ShiftMerged();
            });
        }

        /**
         *  Bug 35084: cloning cells with formula
         *
         *  The test is disabled because cloning of sheets is not supported in SXSSF
         */

        [Test]
        public override void Bug35084() {
            //thrown.Expect(typeof(Exception));
            //thrown.ExpectMessage("NotImplemented");
            
            Assert.Throws<RuntimeException>(() => {
                base.Bug35084();
            });
        }

        [Test]
        public override void GetCellComment() {
            // TODO: Reading cell comments via Sheet does not work currently as it tries 
            // to access the underlying sheet for this, but comments are stored as
            // properties on Cells...
        }

        [Test]
        public void OverrideFlushedRows() {
            IWorkbook wb = new SXSSFWorkbook(3);
            try {
                ISheet sheet = wb.CreateSheet();

                sheet.CreateRow(1);
                sheet.CreateRow(2);
                sheet.CreateRow(3);
                sheet.CreateRow(4);
                ((SXSSFSheet)sheet).FlushRows();

                Assert.Throws<ArgumentException>(() => {
                    sheet.CreateRow(1);
                }, "Attempting to write a row[1] in the range [0,1] that is already written to disk.");
            } finally {
                wb.Close();
            }
        }

        [Test]
        public void OverrideRowsInTemplate() {
            XSSFWorkbook template = new XSSFWorkbook();
            template.CreateSheet().CreateRow(1);

            IWorkbook wb = new SXSSFWorkbook(template);
            try {
                ISheet sheet = wb.GetSheetAt(0);

                try {
                    sheet.CreateRow(1);
                    Assert.Fail("expected exception");
                } catch (Exception e) {
                    ClassicAssert.AreEqual("Attempting to write a row[1] in the range [0,1] that is already written to disk.", e.Message);
                }
                try {
                    sheet.CreateRow(0);
                    Assert.Fail("expected exception");
                } catch (Exception e) {
                    ClassicAssert.AreEqual("Attempting to write a row[0] in the range [0,1] that is already written to disk.", e.Message);
                }
                sheet.CreateRow(2);
            } finally {
                wb.Close();
                template.Close();
            }
        }

        [Test]
        public void AppendRowsToTemplate()
        {
            XSSFWorkbook template = new XSSFWorkbook();
            ISheet templateSheet = template.CreateSheet();
            templateSheet.CreateRow(1).CreateCell(0).SetCellValue("first");
            templateSheet.CreateRow(2).CreateCell(0).SetCellValue("second");

            using SXSSFWorkbook workbook = new SXSSFWorkbook(template, 1);
            SXSSFSheet sheet = (SXSSFSheet)workbook.GetSheetAt(0);
            Assert.That(sheet.FirstRowNum, Is.EqualTo(1));
            Assert.That(sheet.LastRowNum, Is.EqualTo(2));
            Assert.That(sheet.PhysicalNumberOfRows, Is.EqualTo(2));

            IRow appended = sheet.CreateRow(sheet.LastRowNum + 1);
            Assert.That(appended.RowNum, Is.EqualTo(3));
            appended.CreateCell(0).SetCellValue("third");
            sheet.CreateRow(5).CreateCell(0).SetCellValue("fourth");
            Assert.That(sheet.FirstRowNum, Is.EqualTo(1));
            Assert.That(sheet.LastRowNum, Is.EqualTo(5));
            Assert.That(sheet.PhysicalNumberOfRows, Is.EqualTo(4));

            sheet.FlushRows();
            Assert.That(sheet.FirstRowNum, Is.EqualTo(1));
            Assert.That(sheet.LastRowNum, Is.EqualTo(5));
            Assert.That(sheet.PhysicalNumberOfRows, Is.EqualTo(4));

            using IWorkbook reopened = SXSSFITestDataProvider.instance.WriteOutAndReadBack(workbook);
            ISheet saved = reopened.GetSheetAt(0);
            Assert.That(saved.GetRow(1).GetCell(0).StringCellValue, Is.EqualTo("first"));
            Assert.That(saved.GetRow(2).GetCell(0).StringCellValue, Is.EqualTo("second"));
            Assert.That(saved.GetRow(3).GetCell(0).StringCellValue, Is.EqualTo("third"));
            Assert.That(saved.GetRow(5).GetCell(0).StringCellValue, Is.EqualTo("fourth"));
        }

        [Test]
        public void CountSparseRowsAfterFlush()
        {
            using SXSSFWorkbook workbook = new SXSSFWorkbook(1);
            SXSSFSheet sheet = (SXSSFSheet)workbook.CreateSheet();
            sheet.CreateRow(3);
            sheet.CreateRow(5);
            sheet.CreateRow(7);
            Assert.That(sheet.PhysicalNumberOfRows, Is.EqualTo(3));

            sheet.FlushRows();
            Assert.That(sheet.FirstRowNum, Is.EqualTo(3));
            Assert.That(sheet.LastRowNum, Is.EqualTo(7));
            Assert.That(sheet.PhysicalNumberOfRows, Is.EqualTo(3));
            Assert.That(sheet.CreateRow(sheet.LastRowNum + 1).RowNum, Is.EqualTo(8));
            Assert.That(sheet.PhysicalNumberOfRows, Is.EqualTo(4));
        }

        [Test]
        public void RejectRowAlreadyFlushedByWindow()
        {
            using SXSSFWorkbook workbook = new SXSSFWorkbook(1);
            SXSSFSheet sheet = (SXSSFSheet)workbook.CreateSheet();
            sheet.CreateRow(3);
            sheet.CreateRow(5);

            Assert.Throws<ArgumentException>(() => sheet.CreateRow(3));
            Assert.That(sheet.PhysicalNumberOfRows, Is.EqualTo(2));
        }

        [Test]
        public void RemoveAppendedRowFromTemplate()
        {
            using XSSFWorkbook template = new XSSFWorkbook();
            ISheet templateSheet = template.CreateSheet();
            templateSheet.CreateRow(1);
            templateSheet.CreateRow(2);

            using SXSSFWorkbook workbook = new SXSSFWorkbook(template, 1);
            SXSSFSheet sheet = (SXSSFSheet)workbook.GetSheetAt(0);
            IRow appended = sheet.CreateRow(3);
            sheet.RemoveRow(appended);

            Assert.That(sheet.LastRowNum, Is.EqualTo(2));
            Assert.That(sheet.PhysicalNumberOfRows, Is.EqualTo(2));
        }

        [Test]
        public void AppendToEmptyTemplate()
        {
            XSSFWorkbook template = new XSSFWorkbook();
            template.CreateSheet();
            using SXSSFWorkbook workbook = new SXSSFWorkbook(template);
            ISheet sheet = workbook.GetSheetAt(0);
            Assert.That(sheet.FirstRowNum, Is.Zero);
            Assert.That(sheet.LastRowNum, Is.Zero);
            Assert.That(sheet.PhysicalNumberOfRows, Is.Zero);
            sheet.CreateRow(0);
            Assert.That(sheet.PhysicalNumberOfRows, Is.EqualTo(1));
        }

        private static int[] OutlineLevels(ISheet sheet, int rows)
        {
            int[] levels = new int[rows];
            for(int i = 0; i < rows; i++)
            {
                levels[i] = sheet.GetRow(i).OutlineLevel;
            }
            return levels;
        }

        [Test]
        public void GroupAndUngroupRowsInWindow()
        {
            using(SXSSFWorkbook wb = new SXSSFWorkbook())
            {
                ISheet sheet = wb.CreateSheet();
                for(int i = 0; i < 6; i++)
                {
                    sheet.CreateRow(i).CreateCell(0).SetCellValue(i);
                }

                sheet.GroupRow(0, 1);
                ClassicAssert.AreEqual(new int[] { 1, 1, 0, 0, 0, 0 }, OutlineLevels(sheet, 6));

                sheet.GroupRow(1, 4);
                ClassicAssert.AreEqual(new int[] { 1, 2, 1, 1, 1, 0 }, OutlineLevels(sheet, 6));

                // A row that is in no group stays at level 0.
                sheet.UngroupRow(0, 1);
                sheet.UngroupRow(5, 5);
                ClassicAssert.AreEqual(new int[] { 0, 1, 1, 1, 1, 0 }, OutlineLevels(sheet, 6));

                using(IWorkbook reopened = SXSSFITestDataProvider.instance.WriteOutAndReadBack(wb))
                {
                    XSSFSheet saved = (XSSFSheet) reopened.GetSheetAt(0);
                    ClassicAssert.AreEqual(new int[] { 0, 1, 1, 1, 1, 0 }, OutlineLevels(saved, 6));
                    ClassicAssert.Greater((int) saved.GetCTWorksheet().sheetFormatPr.outlineLevelRow, 0);
                }
            }
        }

        [Test]
        public void UngroupRowsOfTemplate()
        {
            using(XSSFWorkbook template = new XSSFWorkbook())
            {
                ISheet templateSheet = template.CreateSheet();
                templateSheet.CreateRow(0).CreateCell(0).SetCellValue("template");
                templateSheet.GroupRow(0, 0);

                using(SXSSFWorkbook wb = new SXSSFWorkbook(template))
                {
                    ISheet sheet = wb.GetSheetAt(0);
                    sheet.CreateRow(1).CreateCell(0).SetCellValue("window");
                    sheet.GroupRow(1, 1);

                    sheet.UngroupRow(0, 1);

                    ClassicAssert.AreEqual(0, templateSheet.GetRow(0).OutlineLevel);
                    ClassicAssert.AreEqual(0, sheet.GetRow(1).OutlineLevel);
                }
            }
        }

        [Test]
        public void ChangeRowNum()
        {
            SXSSFWorkbook wb = new SXSSFWorkbook(3);
            SXSSFSheet sheet = wb.CreateSheet() as SXSSFSheet;
            SXSSFRow row0 = sheet.CreateRow(0) as SXSSFRow;
            SXSSFRow row1 = sheet.CreateRow(1) as SXSSFRow;
            sheet.ChangeRowNum(row0, 2);

            ClassicAssert.AreEqual(1, row1.RowNum, "Row 1 knows its row number");
            ClassicAssert.AreEqual(2, row0.RowNum, "Row 2 knows its row number");
            ClassicAssert.AreEqual(1, sheet.GetRowNum(row1), "Sheet knows Row 1's row number");
            ClassicAssert.AreEqual(2, sheet.GetRowNum(row0), "Sheet knows Row 2's row number");
            var it = sheet.GetEnumerator();
            it.MoveNext();
            ClassicAssert.AreEqual(row1, it.Current, "Sheet row iteratation order should be ascending");

            wb.Close();
        }
    }
}

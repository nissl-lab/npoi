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
namespace TestCases.XSSF.Streaming
{
    using System;
    using System.Collections.Generic;
    using NPOI.SS.UserModel;
    using NPOI.SS.Util;
    using NPOI.XSSF.Streaming;
    using NUnit.Framework;using NUnit.Framework.Legacy;


    /**
     * Tests the auto-sizing behaviour of {@link SXSSFSheet} when not all
     * rows fit into the memory window size etc.
     * 
     * @see Bug #57450 which reported the original mis-behaviour
     */
    [TestFixture]
    public class TestAutoSizeColumnTracker
    {

        private SXSSFSheet sheet;
        private SXSSFWorkbook workbook;
        private AutoSizeColumnTracker tracker;
        private static SortedSet<int> columns;
        static TestAutoSizeColumnTracker() {
            SortedSet<int> _columns = new SortedSet<int>();
            _columns.Add(0);
            _columns.Add(1);
            _columns.Add(3);
            columns = (_columns);
        }
        private static String SHORT_MESSAGE = "short";
        private static String LONG_MESSAGE = "This is a test of a long message! This is a test of a long message!";

        [SetUp]
        public void SetUpSheetAndWorkbook() {
            workbook = new SXSSFWorkbook();
            sheet = workbook.CreateSheet() as SXSSFSheet;
            tracker = new AutoSizeColumnTracker(sheet);
        }

        [TearDown]
        public void TearDownSheetAndWorkbook() {
            if (sheet != null) {
                sheet.Dispose();
            }
            if (workbook != null) {
                workbook.Close();
            }
        }

        [Test]
        public void trackAndUntrackColumn() {
            Assume.That(tracker.TrackedColumns.Count == 0);
            tracker.TrackColumn(0);
            ISet<int> expected = new HashSet<int>();
            expected.Add(0);
            ClassicAssert.AreEqual(expected, tracker.TrackedColumns);
            tracker.UntrackColumn(0);
            ClassicAssert.IsTrue(tracker.TrackedColumns.Count == 0);
        }

        [Test]
        public void trackAndUntrackColumns() {
            Assume.That(tracker.TrackedColumns.Count == 0);
            tracker.TrackColumns(columns);
            ClassicAssert.AreEqual(columns, tracker.TrackedColumns);
            tracker.UntrackColumn(3);
            tracker.UntrackColumn(0);
            tracker.UntrackColumn(1);
            ClassicAssert.IsTrue(tracker.TrackedColumns.Count == 0);
            tracker.TrackColumn(0);
            tracker.TrackColumns(columns);
            tracker.UntrackColumn(4);
            ClassicAssert.AreEqual(columns, tracker.TrackedColumns);
            tracker.UntrackColumns(columns);
            ClassicAssert.IsTrue(tracker.TrackedColumns.Count == 0);
        }

        [Test]
        public void trackAndUntrackAllColumns() {
            Assume.That(tracker.TrackedColumns.Count == 0);
            tracker.TrackAllColumns();
            ClassicAssert.IsTrue(tracker.TrackedColumns.Count == 0);

            IRow row = sheet.CreateRow(0);
            foreach (int column in columns) {
                row.CreateCell(column);
            }
            // implicitly track the columns
            tracker.UpdateColumnWidths(row);
            ClassicAssert.AreEqual(columns, tracker.TrackedColumns);

            tracker.UntrackAllColumns();
            ClassicAssert.IsTrue(tracker.TrackedColumns.Count == 0);
        }

        [Test]
        public void isColumnTracked() {
            ClassicAssert.IsFalse(tracker.IsColumnTracked(0));
            tracker.TrackColumn(0);
            ClassicAssert.IsTrue(tracker.IsColumnTracked(0));
            tracker.UntrackColumn(0);
            ClassicAssert.IsFalse(tracker.IsColumnTracked(0));
        }

        [Test]
        public void GetTrackedColumns() {
            Assume.That(tracker.TrackedColumns.Count == 0);

            foreach (int column in columns) {
                tracker.TrackColumn(column);
            }

            ClassicAssert.AreEqual(3, tracker.TrackedColumns.Count);
            ClassicAssert.AreEqual(columns, tracker.TrackedColumns);
        }

        [Test]
        public void isAllColumnsTracked() {
            ClassicAssert.IsFalse(tracker.IsAllColumnsTracked());
            tracker.TrackAllColumns();
            ClassicAssert.IsTrue(tracker.IsAllColumnsTracked());
            tracker.UntrackAllColumns();
            ClassicAssert.IsFalse(tracker.IsAllColumnsTracked());
        }

        [Test]
        public void updateColumnWidths_and_getBestFitColumnWidth() {
            tracker.TrackAllColumns();
            IRow row1 = sheet.CreateRow(0);
            IRow row2 = sheet.CreateRow(1);
            // A1, B1, D1
            foreach (int column in columns) {
                row1.CreateCell(column).SetCellValue(LONG_MESSAGE);
                row2.CreateCell(column + 1).SetCellValue(SHORT_MESSAGE);
            }
            tracker.UpdateColumnWidths(row1);
            tracker.UpdateColumnWidths(row2);
            sheet.AddMergedRegion(CellRangeAddress.ValueOf("D1:E1"));

            assumeRequiredFontsAreInstalled(workbook, row1.GetCell(columns.GetEnumerator().Current));

            // Excel 2013 and LibreOffice 4.2.8.2 both treat columns with merged regions as blank
            /**    A     B    C      D   E
             * 1 LONG  LONG        LONGMERGE
             * 2       SHORT SHORT     SHORT
             */

            // Use dynamically-measured widths so the test is platform-independent.
            // Column A (0) has LONG, no merge → reference for longMsgWidth.
            // Column C (2) has SHORT, no merge → reference for shortMsgWidth.
            int longMsgWidth = tracker.GetBestFitColumnWidth(0, false);
            int shortMsgWidth = tracker.GetBestFitColumnWidth(2, false);
            ClassicAssert.IsTrue(longMsgWidth > shortMsgWidth,
                $"LONG message width ({longMsgWidth}) should be greater than SHORT message width ({shortMsgWidth})");

            CheckColumnWidth(longMsgWidth, 0, true);
            CheckColumnWidth(longMsgWidth, 0, false);
            CheckColumnWidth(longMsgWidth, 1, true);
            CheckColumnWidth(longMsgWidth, 1, false);
            CheckColumnWidth(shortMsgWidth, 2, true);
            CheckColumnWidth(shortMsgWidth, 2, false);
            CheckColumnWidth(-1, 3, true);
            CheckColumnWidth(longMsgWidth, 3, false);
            CheckColumnWidth(shortMsgWidth, 4, true); //but is it really? shouldn't autosizing column E use "" from E1 and SHORT from E2?
            CheckColumnWidth(shortMsgWidth, 4, false);
        }

        [Test]
        public void UpdateColumnWidths_MatchesPerCellWidths() {
            tracker.TrackAllColumns();
            DataFormatter formatter = new DataFormatter();
            int defaultCharWidth = SheetUtil.GetDefaultCharWidth(workbook);
            double[,] expected = { { -1, -1 }, { -1, -1 } };

            void Track(IRow row) {
                tracker.UpdateColumnWidths(row);
                for (int merged = 0; merged <= 1; merged++) {
                    for (int column = 0; column <= 1; column++) {
                        expected[merged, column] = Math.Max(expected[merged, column],
                            SheetUtil.GetCellWidth(row.GetCell(column), defaultCharWidth, formatter, merged == 1));
                    }
                }
            }

            sheet.AddMergedRegion(CellRangeAddress.ValueOf("A1:B1"));
            IRow row1 = sheet.CreateRow(0);
            row1.CreateCell(0).SetCellValue(LONG_MESSAGE);
            row1.CreateCell(1).SetCellValue(SHORT_MESSAGE);
            Track(row1);
            IRow row2 = sheet.CreateRow(1);
            row2.CreateCell(0).SetCellValue(SHORT_MESSAGE);
            row2.CreateCell(1).SetCellValue(12345.678);
            Track(row2);

            sheet.AddMergedRegion(CellRangeAddress.ValueOf("A3:B3"));
            IRow row3 = sheet.CreateRow(2);
            row3.CreateCell(0).SetCellValue(LONG_MESSAGE + LONG_MESSAGE);
            row3.CreateCell(1).SetCellValue(SHORT_MESSAGE);
            Track(row3);

            // replace a region without changing the region count
            sheet.RemoveMergedRegion(1);
            sheet.AddMergedRegion(CellRangeAddress.ValueOf("A4:B4"));
            IRow row4 = sheet.CreateRow(3);
            row4.CreateCell(0).SetCellValue(LONG_MESSAGE + LONG_MESSAGE + LONG_MESSAGE);
            row4.CreateCell(1).SetCellValue(SHORT_MESSAGE);
            Track(row4);

            for (int merged = 0; merged <= 1; merged++) {
                for (int column = 0; column <= 1; column++) {
                    ClassicAssert.AreEqual((int)(256 * expected[merged, column]),
                        tracker.GetBestFitColumnWidth(column, merged == 1),
                        $"column {column}, useMergedCells {merged == 1}");
                }
            }
        }

        private void CheckColumnWidth(int expectedWidth, int column, bool useMergedCells) {
            int bestFitWidth = tracker.GetBestFitColumnWidth(column, useMergedCells);
            if (bestFitWidth < 0 && expectedWidth < 0) return;
            double abs_error = Math.Abs(bestFitWidth - expectedWidth);
            double rel_error = abs_error / expectedWidth;
            if (rel_error > 0.25) {
                Assert.Fail("check column width: " +
                        rel_error + ", " + abs_error + ", " +
                        expectedWidth + ", " + bestFitWidth);
            }

        }

        private static void assumeRequiredFontsAreInstalled(IWorkbook workbook, ICell cell) {
            // autoSize will fail if required fonts are not installed, skip this test then
            IFont font = workbook.GetFontAt(cell.CellStyle.FontIndex);
            Assume.That(SheetUtil.CanComputeColumnWidth(font),
                "Cannot verify autoSizeColumn() because the necessary Fonts are not installed on this machine: " + font);
        }
    }
}

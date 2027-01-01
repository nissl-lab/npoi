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

namespace NPOI.SS.Util
{
    using NPOI.HSSF.UserModel;
    using NPOI.SS.UserModel;
    using SkiaSharp;
    using System;
    using System.Collections.Concurrent;
    using System.Collections.Generic;
    using System.Data;
    using System.Globalization;
    using System.Linq;

    /**
     * Helper methods for when working with Usermodel sheets
     *
     * @author Yegor Kozlov
     */
    public class SheetUtil
    {

        // /**
        // * Excel measures columns in units of 1/256th of a character width
        // * but the docs say nothing about what particular character is used.
        // * '0' looks to be a good choice.
        // */
        private static char defaultChar = '0';

        // Default dpi
        private static int dpi = 96;

        private static bool UseEstimatedColumnWidths =>
            AppContext.TryGetSwitch("NPOI.UseEstimatedColumnWidths", out bool enabled) && enabled;

        // /**
        // * This is the multiple that the font height is scaled by when determining the
        // * boundary of rotated text.
        // */
        //private static double fontHeightMultiple = 2.0;

        /**
         *  Dummy formula Evaluator that does nothing.
         *  YK: The only reason of having this class is that
         *  {@link NPOI.SS.UserModel.DataFormatter#formatCellValue(NPOI.SS.UserModel.Cell)}
         *  returns formula string for formula cells. Dummy Evaluator Makes it to format the cached formula result.
         *
         *  See Bugzilla #50021 
         */
        private static IFormulaEvaluator dummyEvaluator = new DummyEvaluator();
        public class DummyEvaluator : IFormulaEvaluator
        {
            public void ClearAllCachedResultValues() { }
            public void NotifySetFormula(ICell cell) { }
            public void NotifyDeleteCell(ICell cell) { }
            public void NotifyUpdateCell(ICell cell) { }
            public CellValue Evaluate(ICell cell) { return null; }
            public ICell EvaluateInCell(ICell cell) { return null; }
            public bool IgnoreMissingWorkbooks { get; set; }
            public void SetupReferencedWorkbooks(Dictionary<String, IFormulaEvaluator> workbooks) { }
            public void EvaluateAll() { }

            public CellType EvaluateFormulaCell(ICell cell)
            {
                return cell.CachedFormulaResultType;
            }

            public bool DebugEvaluationOutputForNextEval
            {
                get
                {
                    throw new NotImplementedException();
                }
                set
                {
                    throw new NotImplementedException();
                }
            }
        }
        public static IRow CopyRow(ISheet sourceSheet, int sourceRowIndex, ISheet targetSheet, int targetRowIndex)
        {
            // Get the source / new row
            IRow newRow = targetSheet.GetRow(targetRowIndex);
            IRow sourceRow = sourceSheet.GetRow(sourceRowIndex);

            // If the row exist in destination, push down all rows by 1 else create a new row
            if (newRow != null)
            {
                targetSheet.RemoveRow(newRow);
            }
            newRow = targetSheet.CreateRow(targetRowIndex);
            if (sourceRow == null)
                throw new ArgumentNullException("source row doesn't exist");
            // Loop through source columns to add to new row
            for (int i = sourceRow.FirstCellNum; i < sourceRow.LastCellNum; i++)
            {
                // Grab a copy of the old/new cell
                ICell oldCell = sourceRow.GetCell(i);

                // If the old cell is null jump to next cell
                if (oldCell == null)
                {
                    continue;
                }
                ICell newCell = newRow.CreateCell(i);

                if (oldCell.CellStyle != null)
                {
                    // apply style from old cell to new cell 
                    newCell.CellStyle = oldCell.CellStyle;
                }

                // If there is a cell comment, copy
                if (oldCell.CellComment != null)
                {
                    sourceSheet.CopyComment(oldCell, newCell);
                }

                // If there is a cell hyperlink, copy
                if (oldCell.Hyperlink != null)
                {
                    newCell.Hyperlink = oldCell.Hyperlink;
                }

                // Set the cell data type
                newCell.SetCellType(oldCell.CellType);

                // Set the cell data value
                switch (oldCell.CellType)
                {
                    case CellType.Blank:
                        newCell.SetCellValue(oldCell.StringCellValue);
                        break;
                    case CellType.Boolean:
                        newCell.SetCellValue(oldCell.BooleanCellValue);
                        break;
                    case CellType.Error:
                        newCell.SetCellErrorValue(oldCell.ErrorCellValue);
                        break;
                    case CellType.Formula:
                        newCell.SetCellFormula(oldCell.CellFormula);
                        break;
                    case CellType.Numeric:
                        newCell.SetCellValue(oldCell.NumericCellValue);
                        break;
                    case CellType.String:
                        newCell.SetCellValue(oldCell.RichStringCellValue);
                        break;
                }
            }

            // If there are are any merged regions in the source row, copy to new row
            for (int i = 0; i < sourceSheet.NumMergedRegions; i++)
            {
                CellRangeAddress cellRangeAddress = sourceSheet.GetMergedRegion(i);

                if (cellRangeAddress != null && cellRangeAddress.FirstRow == sourceRow.RowNum)
                {
                    CellRangeAddress newCellRangeAddress = new CellRangeAddress(newRow.RowNum,
                            (newRow.RowNum +
                                    (cellRangeAddress.LastRow - cellRangeAddress.FirstRow
                                            )),
                            cellRangeAddress.FirstColumn,
                            cellRangeAddress.LastColumn);
                    targetSheet.AddMergedRegion(newCellRangeAddress);
                }
            }
            return newRow;
        }

        public static IRow CopyRow(ISheet sheet, int sourceRowIndex, int targetRowIndex)
        {
            if (sourceRowIndex == targetRowIndex)
                throw new ArgumentException("sourceIndex and targetIndex cannot be same");
            // Get the source / new row
            IRow newRow = sheet.GetRow(targetRowIndex);
            IRow sourceRow = sheet.GetRow(sourceRowIndex);

            // If the row exist in destination, push down all rows by 1 else create a new row
            if (newRow != null)
            {
                sheet.ShiftRows(targetRowIndex, sheet.LastRowNum, 1);
            }

            if (sourceRow != null)
            {
                newRow = sheet.CreateRow(targetRowIndex);
                newRow.Height = sourceRow.Height;   //copy row height

                // Loop through source columns to add to new row
                for (int i = sourceRow.FirstCellNum; i < sourceRow.LastCellNum; i++)
                {
                    // Grab a copy of the old/new cell
                    ICell oldCell = sourceRow.GetCell(i);

                    // If the old cell is null jump to next cell
                    if (oldCell == null)
                    {
                        continue;
                    }
                    ICell newCell = newRow.CreateCell(i);

                    if (oldCell.CellStyle != null)
                    {
                        // apply style from old cell to new cell 
                        newCell.CellStyle = oldCell.CellStyle;
                    }

                    // If there is a cell comment, copy
                    if (oldCell.CellComment != null)
                    {
                        sheet.CopyComment(oldCell, newCell);
                    }

                    // If there is a cell hyperlink, copy
                    if (oldCell.Hyperlink != null)
                    {
                        newCell.Hyperlink = oldCell.Hyperlink;
                    }

                    // Set the cell data type
                    newCell.SetCellType(oldCell.CellType);

                    // Set the cell data value
                    switch (oldCell.CellType)
                    {
                        case CellType.Blank:
                            newCell.SetCellValue(oldCell.StringCellValue);
                            break;
                        case CellType.Boolean:
                            newCell.SetCellValue(oldCell.BooleanCellValue);
                            break;
                        case CellType.Error:
                            newCell.SetCellErrorValue(oldCell.ErrorCellValue);
                            break;
                        case CellType.Formula:
                            newCell.SetCellFormula(oldCell.CellFormula);
                            break;
                        case CellType.Numeric:
                            newCell.SetCellValue(oldCell.NumericCellValue);
                            break;
                        case CellType.String:
                            newCell.SetCellValue(oldCell.RichStringCellValue);
                            break;
                    }
                }

                // If there are are any merged regions in the source row, copy to new row
                for (int i = 0; i < sheet.NumMergedRegions; i++)
                {
                    CellRangeAddress cellRangeAddress = sheet.GetMergedRegion(i);
                    if (cellRangeAddress != null && cellRangeAddress.FirstRow == sourceRow.RowNum)
                    {
                        CellRangeAddress newCellRangeAddress = new CellRangeAddress(newRow.RowNum,
                                (newRow.RowNum +
                                        (cellRangeAddress.LastRow - cellRangeAddress.FirstRow
                                                )),
                                cellRangeAddress.FirstColumn,
                                cellRangeAddress.LastColumn);
                        sheet.AddMergedRegion(newCellRangeAddress);
                    }
                }
            }

            return newRow;
        }

        public static double GetRowHeight(IRow row, bool useMergedCells, int firstColumnIdx, int lastColumnIdx)
        {
            double height = -1;

            for (int cellIdx = firstColumnIdx; cellIdx <= lastColumnIdx; ++cellIdx)
            {
                ICell cell = row.GetCell(cellIdx);
                if (row != null && cell != null)
                {
                    double cellHeight = GetCellHeight(cell, useMergedCells);
                    height = Math.Max(height, cellHeight);
                }
            }

            return height;
        }

        public static double GetRowHeight(ISheet sheet, int rowIdx, bool useMergedCells, int firstColumnIdx, int lastColumnIdx)
        {
            IRow row = sheet.GetRow(rowIdx);
            return GetRowHeight(row, useMergedCells, firstColumnIdx, lastColumnIdx);
        }

        public static double GetRowHeight(IRow row, bool useMergedCells)
        {
            if (row == null)
            {
                return -1;
            }

            double rowHeight = -1;

            foreach (var cell in row.Cells)
            {
                double cellHeight = GetCellHeight(cell, useMergedCells);
                rowHeight = Math.Max(rowHeight, cellHeight);
            }

            return rowHeight;
        }

        public static double GetRowHeight(ISheet sheet, int rowIdx, bool useMergedCells)
        {
            IRow row = sheet.GetRow(rowIdx);

            return GetRowHeight(row, useMergedCells);
        }

        public static double GetCellHeight(ICell cell, bool useMergedCells)
        {
            ICell cellToMeasure = useMergedCells ? GetFirstCellFromMergedRegion(cell) : cell;

            double stringHeight = GetActualHeight(cellToMeasure);
            int numberOfRowsInMergedRegion = useMergedCells ? GetNumberOfRowsInMergedRegion(cellToMeasure) : 1;

            return GetCellConetntHeight(stringHeight, numberOfRowsInMergedRegion);
        }

        private static ICell GetFirstCellFromMergedRegion(ICell cell)
        {
            foreach (var region in cell.Sheet.MergedRegions)
            {
                if (region.IsInRange(cell.RowIndex, cell.ColumnIndex))
                {
                    return cell.Sheet.GetRow(region.FirstRow).GetCell(region.FirstColumn);
                }
            }

            return cell;
        }

        private static double GetActualHeight(ICell cell)
        {
            string stringValue = GetCellStringValue(cell);
            using SKFont windowsFont = GetWindowsFont(cell);

            if (cell.CellStyle.Rotation != 0)
            {
                return GetRotatedContentHeight(cell, stringValue, windowsFont);
            }

            double height = GetContentHeight(stringValue, windowsFont);

            if (cell.CellStyle.WrapText && height > 0)
            {
                int column = cell.ColumnIndex;
                ISheet sheet = cell.Sheet;
                double columnWidth = GetColumnWidth(sheet, column, false);
                if (columnWidth > 0)
                {
                    int defaultCharWidth = GetDefaultCharWidth(sheet.Workbook);
                    double cellWidthPx = (columnWidth / 256.0) * defaultCharWidth;
                    double textWidth = GetTextWidth(stringValue, windowsFont);
                    if (textWidth > cellWidthPx)
                    {
                        double wrappedLines = Math.Ceiling(textWidth / cellWidthPx);
                        height *= wrappedLines;
                    }
                }
            }

            return height;
        }

        private static double GetTextWidth(string stringValue, SKFont windowsFont)
        {
            if (string.IsNullOrEmpty(stringValue))
                return 0;

            try
            {
                return windowsFont.MeasureText(stringValue);
            }
            catch
            {
                return stringValue.Length * windowsFont.Size * 0.5;
            }
        }

        private static int GetNumberOfRowsInMergedRegion(ICell cell)
        {
            foreach (var region in cell.Sheet.MergedRegions)
            {
                if (region.IsInRange(cell.RowIndex, cell.ColumnIndex))
                {
                    return 1 + region.LastRow - region.FirstRow;
                }
            }

            return 1;
        }

        private static double GetCellConetntHeight(double actualHeight, int numberOfRowsInMergedRegion)
        {
            return Math.Max(-1, actualHeight / numberOfRowsInMergedRegion);
        }

        private static string GetCellStringValue(ICell cell)
        {
            CellType cellType = cell.CellType == CellType.Formula ? cell.CachedFormulaResultType : cell.CellType;

            if (cellType == CellType.String)
            {
                return cell.RichStringCellValue.String;
            }

            if (cellType == CellType.Boolean)
            {
                return cell.BooleanCellValue.ToString().ToUpper() + defaultChar;
            }

            if (cellType == CellType.Numeric)
            {
                string stringValue;

                try
                {
                    DataFormatter formatter = new DataFormatter();
                    stringValue = formatter.FormatCellValue(cell, dummyEvaluator);
                }
                catch
                {
                    stringValue = cell.NumericCellValue.ToString();
                }

                return stringValue + defaultChar;
            }

            return null;
        }

        private static SKFont GetWindowsFont(ICell cell)
        {
            var wb = cell.Sheet.Workbook;
            var style = cell.CellStyle;
            var font = wb.GetFontAt(style.FontIndex);

            return IFont2Font(font);
        }

        private static double GetRotatedContentHeight(ICell cell, string stringValue, SKFont windowsFont)
        {
            if (string.IsNullOrEmpty(stringValue))
                return 0;

            var angle = cell.CellStyle.Rotation * 2.0 * Math.PI / 360.0;
            try
            {
                float textWidth = windowsFont.MeasureText(stringValue);
                // Use the em-square height (font size in pixels) for the vertical component,
                // consistent with GetContentHeight and SixLabors.Fonts MeasureAdvance.
                float textHeight = windowsFont.Size;

                var x1 = Math.Abs(textHeight * Math.Cos(angle));
                var x2 = Math.Abs(textWidth * Math.Sin(angle));

                return Math.Round(x1 + x2, 0, MidpointRounding.ToEven);
            }
            catch (Exception)
            {
                // Fallback: use font size (in pixels at the configured DPI)
                return Math.Round(windowsFont.Size, 0, MidpointRounding.ToEven);
            }
        }

        private static double GetContentHeight(string stringValue, SKFont windowsFont)
        {
            if (string.IsNullOrEmpty(stringValue))
                return 0;

            // The height corresponds to the font's em-square (i.e. the configured point size
            // converted to pixels at the target DPI), which matches what SixLabors.Fonts
            // TextMeasurer.MeasureAdvance returned for line height.
            return Math.Round(windowsFont.Size, 0, MidpointRounding.ToEven);
        }

        /**
         * Compute width of a single cell
         *
         * @param cell the cell whose width is to be calculated
         * @param defaultCharWidth the width of a single character
         * @param formatter formatter used to prepare the text to be measured
         * @param useMergedCells    whether to use merged cells
         * @return  the width in pixels or -1 if cell is empty
         */
        public static double GetCellWidth(ICell cell, int defaultCharWidth, DataFormatter formatter, bool useMergedCells)
        {
            return GetCellWidth(cell, defaultCharWidth, formatter, useMergedCells, cell.Sheet.MergedRegions);
        }

        /// <summary>
        /// Compute width of a single cell using a pre-fetched list of merged regions.
        /// Use this when measuring many cells to avoid re-reading the merged regions of the sheet per cell.
        /// </summary>
        /// <param name="cell">the cell whose width is to be calculated</param>
        /// <param name="defaultCharWidth">the width of a single character</param>
        /// <param name="formatter">formatter used to prepare the text to be measured</param>
        /// <param name="useMergedCells">whether to use merged cells</param>
        /// <param name="mergedRegions">the merged regions of the sheet that contains <paramref name="cell"/></param>
        /// <returns>the width in pixels or -1 if cell is empty</returns>
        public static double GetCellWidth(ICell cell, int defaultCharWidth, DataFormatter formatter, bool useMergedCells,
            IList<CellRangeAddress> mergedRegions)
        {
            IWorkbook wb = cell.Sheet.Workbook;
            IRow row = cell.Row;
            int column = cell.ColumnIndex;

            int colspan = 1;
            foreach (CellRangeAddress region in mergedRegions)
            {
                if (ContainsCell(region, row.RowNum, column))
                {
                    if (!useMergedCells)
                    {
                        // If we're not using merged cells, skip this one and move on to the next.
                        return -1;
                    }
                    cell = row.GetCell(region.FirstColumn);
                    colspan = 1 + region.LastColumn - region.FirstColumn;
                }
            }

            if (cell == null)
            {
                // the row has no cell in the first column of the merged region, so there is nothing to measure
                return -1;
            }

            IFont font = wb.GetFontAt(cell.CellStyle.FontIndex);
            using SKFont windowsFont = UseEstimatedColumnWidths ? null : IFont2Font(font);

            return MeasureCellWidth(cell, defaultCharWidth, formatter, colspan, font, windowsFont);
        }

        private static double GetCellWidth(int defaultCharWidth, int colspan,
            ICellStyle style, double width, string str, IFont font, SKFont windowsFont, ICell cell)
        {
            double textHeight = GetFontSizeInPixels(font);
            double textWidth = str.Length * textHeight * 0.5;
            if (windowsFont != null)
            {
                try
                {
                    float measuredWidth = windowsFont.MeasureText(str);
                    windowsFont.GetFontMetrics(out SKFontMetrics metrics);
                    textWidth = measuredWidth;
                    textHeight = metrics.Descent - metrics.Ascent;
                }
                catch (Exception)
                {
                    // Use the estimated dimensions if the font cannot be measured.
                }
            }

            if (style.Rotation != 0)
            {
                double angle = style.Rotation * 2.0 * Math.PI / 360.0;
                textWidth = Math.Abs(textHeight * Math.Sin(angle)) + Math.Abs(textWidth * Math.Cos(angle));
            }

            double actualWidth = Math.Round(textWidth, 0, MidpointRounding.ToEven);
            int padding = 5;
            double correction = 1.05;
            width = Math.Max(width, ((actualWidth + padding) / colspan / defaultCharWidth * correction) + cell.CellStyle.Indention);
            return width;
        }

        /// <summary>
        /// Shared cell measurement logic used by both the public GetCellWidth and the
        /// optimized internal overload. Handles cell type resolution, text extraction,
        /// and width calculation.
        /// </summary>
        private static double MeasureCellWidth(ICell cell, int defaultCharWidth, DataFormatter formatter,
            int colspan, IFont font, SKFont windowsFont)
        {
            CellType cellType = cell.CellType;

            // for formula cells we compute the cell width for the cached formula result
            if (cellType == CellType.Formula)
                cellType = cell.CachedFormulaResultType;

            double width = -1;

            if (cellType == CellType.String)
            {
                IRichTextString rt = cell.RichStringCellValue;
                String[] lines = rt.String.Split("\n".ToCharArray());
                for (int i = 0; i < lines.Length; i++)
                {
                    String txt = lines[i];

                    //AttributedString str = new AttributedString(txt);
                    //copyAttributes(font, str, 0, txt.length());
                    if (rt.NumFormattingRuns > 0)
                    {
                        // TODO: support rich text fragments
                    }

                    width = GetCellWidth(defaultCharWidth, colspan, cell.CellStyle, width, txt, font, windowsFont, cell);
                }
            }
            else
            {
                String sval = null;
                if (cellType == CellType.Numeric)
                {
                    // Try to get it formatted to look the same as excel
                    try
                    {
                        sval = formatter.FormatCellValue(cell, dummyEvaluator);
                    }
                    catch
                    {
                        sval = cell.NumericCellValue.ToString();
                    }
                }
                else if (cellType == CellType.Boolean)
                {
                    sval = cell.BooleanCellValue.ToString().ToUpper();
                }
                if (sval != null)
                {
                    String txt = sval;
                    //str = new AttributedString(txt);
                    //copyAttributes(font, str, 0, txt.length());
                    width = GetCellWidth(defaultCharWidth, colspan, cell.CellStyle, width, txt, font, windowsFont, cell);
                }
            }

            return width;
        }

        // /**
        // * Drawing context to measure text
        // */
        //private static FontRenderContext fontRenderContext = new FontRenderContext(null, true, true);

        /**
         * Compute width of a column and return the result
         *
         * @param sheet the sheet to calculate
         * @param column    0-based index of the column
         * @param useMergedCells    whether to use merged cells
         * @param maxRows   limit the scope to maxRows rows to speed up the function, or leave 0 (optional)
         * @return  the width in pixels or -1 if all cells are empty
         */
        public static double GetColumnWidth(ISheet sheet, int column, bool useMergedCells, int maxRows = 0)
        {
            return GetColumnWidth(sheet, column, useMergedCells, sheet.FirstRowNum, sheet.LastRowNum, maxRows);
        }
        /**
         * Compute width of a column based on a subset of the rows and return the result
         *
         * @param sheet the sheet to calculate
         * @param column    0-based index of the column
         * @param useMergedCells    whether to use merged cells
         * @param firstRow  0-based index of the first row to consider (inclusive)
         * @param lastRow   0-based index of the last row to consider (inclusive)
         * @param maxRows   limit the scope to maxRows rows to speed up the function, or leave 0 (optional)
         * @return  the width in pixels or -1 if cell is empty
         */
        public static double GetColumnWidth(ISheet sheet, int column, bool useMergedCells, int firstRow, int lastRow, int maxRows = 0)
        {
            DataFormatter formatter = new DataFormatter();
            bool useEstimatedWidths = UseEstimatedColumnWidths;
            int defaultCharWidth = GetDefaultCharWidth(sheet.Workbook, useEstimatedWidths);

            // No need to explore the whole sheet: explore only the first maxRows lines
            if (maxRows > 0 && lastRow - firstRow > maxRows) lastRow = firstRow + maxRows;

            // Build a spatial index: row → CellRangeAddress for merged regions that
            // overlap this column. Turns O(mergedRegions) per cell into O(1) lookup.
            Dictionary<int, CellRangeAddress> mergedRegionIndex = null;
            if (sheet.NumMergedRegions > 0)
            {
                mergedRegionIndex = new Dictionary<int, CellRangeAddress>();
                foreach (CellRangeAddress region in sheet.MergedRegions)
                {
                    if (region.FirstColumn <= column && column <= region.LastColumn)
                    {
                        for (int r = region.FirstRow; r <= region.LastRow; r++)
                        {
                            mergedRegionIndex[r] = region;
                        }
                    }
                }
            }

            // Cache SKFont objects by font index to avoid repeated allocation/disposal
            var fontCache = useEstimatedWidths ? null : new Dictionary<int, SKFont>();
            try
            {
                double width = -1;
                for (int rowIdx = firstRow; rowIdx <= lastRow; ++rowIdx)
                {
                    IRow row = sheet.GetRow(rowIdx);
                    if (row != null)
                    {
                        double cellWidth = GetColumnWidthForRow(
                            row, column, defaultCharWidth, formatter, useMergedCells, mergedRegionIndex, fontCache);
                        width = Math.Max(width, cellWidth);
                    }
                }
                return width;
            }
            finally
            {
                if (fontCache != null)
                {
                    foreach (SKFont cached in fontCache.Values)
                        cached.Dispose();
                }
            }
        }

        /**
         * Get default character width
         *
         * @param wb the workbook to get the default character width from
         * @return default character width
         */
        public static int GetDefaultCharWidth(IWorkbook wb)
        {
            return GetDefaultCharWidth(wb, UseEstimatedColumnWidths);
        }

        private static int GetDefaultCharWidth(IWorkbook wb, bool useEstimatedWidths)
        {
            IFont defaultFont = wb.GetFontAt((short)0);
            if (useEstimatedWidths)
                return Math.Max(1, (int)Math.Ceiling(GetFontSizeInPixels(defaultFont) * 0.5));

            using SKFont font = IFont2Font(defaultFont);

            try
            {
                // Excel uses the measured maximum digit width rounded down to a whole pixel.
                // Keep the divisor positive for fonts whose digit width is less than one pixel.
                return Math.Max(1, (int)font.MeasureText(new string(defaultChar, 1)));
            }
            catch (Exception)
            {
                // Fallback for environments without complete font support (e.g., missing font tables).
                // Returns 7, which is the approximate pixel width of character '0' for Calibri 11pt
                // at 96 DPI — the default Excel font — without full font rendering support.
                return 7;
            }
        }

        /**
         * Compute width of a single cell in a row
         * Convenience method for {@link getCellWidth}
         *
         * @param row the row that contains the cell of interest
         * @param column the column number of the cell whose width is to be calculated
         * @param defaultCharWidth the width of a single character
         * @param formatter formatter used to prepare the text to be measured
         * @param useMergedCells    whether to use merged cells
         * @return  the width in pixels or -1 if cell is empty
         */
        private static double GetColumnWidthForRow(
                IRow row, int column, int defaultCharWidth, DataFormatter formatter, bool useMergedCells)
        {
            if (row == null)
            {
                return -1;
            }

            ICell cell = row.GetCell(column);

            if (cell == null)
            {
                return -1;
            }

            return GetCellWidth(cell, defaultCharWidth, formatter, useMergedCells);
        }

        /// <summary>
        /// Optimized overload that uses a merged region spatial index and font cache
        /// to avoid per-cell overhead when iterating many rows.
        /// </summary>
        private static double GetColumnWidthForRow(
                IRow row, int column, int defaultCharWidth, DataFormatter formatter, bool useMergedCells,
                Dictionary<int, CellRangeAddress> mergedRegionIndex, Dictionary<int, SKFont> fontCache)
        {
            if (row == null)
            {
                return -1;
            }

            ICell cell = row.GetCell(column);

            if (cell == null)
            {
                return -1;
            }

            return GetCellWidth(cell, defaultCharWidth, formatter, useMergedCells, mergedRegionIndex, fontCache);
        }

        /// <summary>
        /// Optimized overload that uses a spatial index for O(1) merged region lookup
        /// and cached SKFont objects. Called from GetColumnWidth to avoid per-cell overhead.
        /// </summary>
        private static double GetCellWidth(ICell cell, int defaultCharWidth, DataFormatter formatter, bool useMergedCells,
            Dictionary<int, CellRangeAddress> mergedRegionIndex, Dictionary<int, SKFont> fontCache)
        {
            IWorkbook wb = cell.Sheet.Workbook;
            IRow row = cell.Row;

            int colspan = 1;
            if (mergedRegionIndex != null && mergedRegionIndex.TryGetValue(row.RowNum, out CellRangeAddress region))
            {
                if (!useMergedCells)
                {
                    // If we're not using merged cells, skip this one and move on to the next.
                    return -1;
                }
                cell = row.GetCell(region.FirstColumn);
                colspan = 1 + region.LastColumn - region.FirstColumn;
            }

            if (cell == null)
            {
                // the row has no cell in the first column of the merged region, so there is nothing to measure
                return -1;
            }

            IFont font = wb.GetFontAt(cell.CellStyle.FontIndex);
            SKFont windowsFont = null;
            if (fontCache != null && !fontCache.TryGetValue(cell.CellStyle.FontIndex, out windowsFont))
            {
                windowsFont = IFont2Font(font);
                fontCache[cell.CellStyle.FontIndex] = windowsFont;
            }

            return MeasureCellWidth(cell, defaultCharWidth, formatter, colspan, font, windowsFont);
        }

        /**
         * Check if the Fonts are installed correctly so that Java can compute the size of
         * columns. 
         * 
         * If a Cell uses a Font which is not available on the operating system then Java may 
         * fail to return useful Font metrics and thus lead to an auto-computed size of 0.
         * 
         *  This method allows to check if computing the sizes for a given Font will succeed or not.
         *
         * @param font The Font that is used in the Cell
         * @return true if computing the size for this Font will succeed, false otherwise
         */
        public static bool CanComputeColumnWidth(IFont font)
        {
            //AttributedString str = new AttributedString("1w");
            //copyAttributes(font, str, 0, "1w".length());

            //TextLayout layout = new TextLayout(str.getIterator(), fontRenderContext);
            //if (layout.getBounds().getWidth() > 0)
            //{
            //    return true;
            //}

            return true;
        }
        // /**
        // * Copy text attributes from the supplied Font to Java2D AttributedString
        // */
        //private static void copyAttributes(IFont font, AttributedString str, int startIdx, int endIdx)
        //{
        //    str.AddAttribute(TextAttribute.FAMILY, font.FontName, startIdx, endIdx);
        //    str.AddAttribute(TextAttribute.SIZE, (float)font.FontHeightInPoints);
        //    if (font.Boldweight == (short)FontBoldWeight.BOLD) str.AddAttribute(TextAttribute.WEIGHT, TextAttribute.WEIGHT_BOLD, startIdx, endIdx);
        //    if (font.IsItalic) str.AddAttribute(TextAttribute.POSTURE, TextAttribute.POSTURE_OBLIQUE, startIdx, endIdx);
        //    TODO-Fonts: not supported: if (font.Underline == (byte)FontUnderlineType.SINGLE) str.AddAttribute(TextAttribute.UNDERLINE, TextAttribute.UNDERLINE_ON, startIdx, endIdx);
        //}

        /**
         * Return the cell, without taking account of merged regions.
         * <p>
         * Use {@link #getCellWithMerges(Sheet, int, int)} if you want the top left
         * cell from merged regions instead when the reference is a merged cell.
         * <p>
         * Use this where you want to know if the given cell is explicitly defined
         * or not.
         *
         * @param sheet The workbook sheet to look at.
         * @param rowIx The 0-based index of the row.
         * @param colIx The 0-based index of the cell.
         * @return cell at the given location, or null if not defined
         * @throws NullPointerException if sheet is null
         */
        public static ICell GetCell(ISheet sheet, int rowIx, int colIx)
        {
            IRow r = sheet.GetRow(rowIx);
            if(r != null)
            {
                return r.GetCell(colIx);
            }
            return null;
        }

#pragma warning disable CA2231 // implement equality operators
        private readonly struct FontCacheKey : IEquatable<FontCacheKey>
#pragma warning restore CA2231
        {
            public FontCacheKey(string fontName, bool bold, bool italic)
            {
                FontName = fontName;
                IsBold = bold;
                IsItalic = italic;
            }

            public readonly string FontName;
            public readonly bool IsBold;
            public readonly bool IsItalic;

            public bool Equals(FontCacheKey other)
            {
                return FontName == other.FontName && IsBold == other.IsBold && IsItalic == other.IsItalic;
            }

            public override bool Equals(object obj)
            {
                return obj is FontCacheKey other && Equals(other);
            }

            public override int GetHashCode()
            {
                unchecked
                {
                    var hashCode = FontName != null ? FontName.GetHashCode() : 0;
                    hashCode = (hashCode * 397) ^ IsBold.GetHashCode();
                    hashCode = (hashCode * 397) ^ IsItalic.GetHashCode();
                    return hashCode;
                }
            }
        }

        // Cache SKTypeface objects (expensive) keyed by font name + style.
        // SKFont (typeface + size) is cheap and created on demand from the cached typeface.
        private static readonly ConcurrentDictionary<FontCacheKey, SKTypeface> TypefaceCache = new();

        /// <summary>
        /// Convert an NPOI IFont to an SkiaSharp SKFont for text measurement.
        /// The returned SKFont has its size set in pixels at 96 DPI (i.e. pointSize * 96 / 72).
        /// Callers are responsible for disposing the returned SKFont.
        /// </summary>
        /// <param name="font1">The NPOI font descriptor.</param>
        /// <returns>An <see cref="SKFont"/> ready for text measurement.</returns>
        public static SKFont IFont2Font(IFont font1)
        {
            var key = new FontCacheKey(font1.FontName, font1.IsBold, font1.IsItalic);
            SKTypeface typeface = TypefaceCache.GetOrAdd(key, IFont2TypefaceImpl);
            // Convert point size to pixels at the configured DPI so that MeasureText returns pixel values.
            float textSizePx = GetFontSizeInPixels(font1);
            return new SKFont(typeface, textSizePx);
        }

        private static float GetFontSizeInPixels(IFont font)
        {
            return (float)font.FontHeightInPoints * dpi / 72f;
        }

        private static SKTypeface IFont2TypefaceImpl(FontCacheKey cacheKey)
        {
            var fontStyle = new SKFontStyle(
                cacheKey.IsBold ? SKFontStyleWeight.Bold : SKFontStyleWeight.Normal,
                SKFontStyleWidth.Normal,
                cacheKey.IsItalic ? SKFontStyleSlant.Italic : SKFontStyleSlant.Upright);

            // Try to find font in system fonts; fall back to Arial, then the default typeface.
            return SKTypeface.FromFamilyName(cacheKey.FontName, fontStyle)
                ?? SKTypeface.FromFamilyName("Arial", fontStyle)
                ?? SKTypeface.Default;
        }

        /// <summary>
        /// Check if the cell is in the specified cell range
        /// </summary>
        /// <param name="cr">the cell range to check in</param>
        /// <param name="rowIx">the row to check</param>
        /// <param name="colIx">the column to check</param>
        /// <returns>return true if the range contains the cell [rowIx, colIx]</returns>
        [Obsolete("deprecated 3.15 beta 2. Use {@link CellRangeAddressBase#isInRange(int, int)}.")]
        public static bool ContainsCell(CellRangeAddress cr, int rowIx, int colIx)
        {
            return cr.IsInRange(rowIx, colIx);
        }

        /**
         * Generate a valid sheet name based on the existing one. Used when cloning sheets.
         *
         * @param srcName the original sheet name to
         * @return clone sheet name
         */
        public static String GetUniqueSheetName(IWorkbook wb, String srcName)
        {
            if (wb.GetSheetIndex(srcName) == -1)
            {
                return srcName;
            }
            int uniqueIndex = 2;
            String baseName = srcName;
            int bracketPos = srcName.LastIndexOf('(');
            if (bracketPos > 0 && srcName.EndsWith(')'))
            {
                String suffix = srcName.Substring(bracketPos + 1, srcName.Length - bracketPos - 2);
                try
                {
                    uniqueIndex = Int32.Parse(suffix.Trim());
                    uniqueIndex++;
                    baseName = srcName.Substring(0, bracketPos).Trim();
                }
                catch (FormatException)
                {
                    // contents of brackets not numeric
                }
            }
            while (true)
            {
                // Try and find the next sheet name that is unique
                String index = (uniqueIndex++).ToString();
                String name;
                if (baseName.Length + index.Length + 2 < 31)
                {
                    name = baseName + " (" + index + ")";
                }
                else
                {
                    name = baseName.Substring(0, 31 - index.Length - 2) + "(" + index + ")";
                }

                //If the sheet name is unique, then Set it otherwise Move on to the next number.
                if (wb.GetSheetIndex(name) == -1)
                {
                    return name;
                }
            }
        }

        /**
         * Return the cell, taking account of merged regions. Allows you to find the
         *  cell who's contents are Shown in a given position in the sheet.
         * 
         * <p>If the cell at the given co-ordinates is a merged cell, this will
         *  return the primary (top-left) most cell of the merged region.</p>
         * <p>If the cell at the given co-ordinates is not in a merged region,
         *  then will return the cell itself.</p>
         * <p>If there is no cell defined at the given co-ordinates, will return
         *  null.</p>
         */
        public static ICell GetCellWithMerges(ISheet sheet, int rowIx, int colIx)
        {
            IRow r = sheet.GetRow(rowIx);
            if (r != null)
            {
                ICell c = r.GetCell(colIx);
                if (c != null)
                {
                    // Normal, non-merged cell
                    return c;
                }
            }

            for (int mr = 0; mr < sheet.NumMergedRegions; mr++)
            {
                CellRangeAddress mergedRegion = sheet.GetMergedRegion(mr);
                if (mergedRegion.IsInRange(rowIx, colIx))
                {
                    // The cell wanted is in this merged range
                    // Return the primary (top-left) cell for the range
                    r = sheet.GetRow(mergedRegion.FirstRow);
                    if (r != null)
                    {
                        return r.GetCell(mergedRegion.FirstColumn);
                    }
                }
            }

            // If we Get here, then the cell isn't defined, and doesn't
            //  live within any merged regions
            return null;
        }
        /// <summary>
        /// Convert a sheet to a DataTable. Note that merged cells are not supported
        /// </summary>
        /// <param name="sheet">original sheet</param>
        /// <param name="firstRowAsHeader">whether first row is column header</param>
        /// <param name="showCalculatedFormulaValue">whether to show evaluated value of a formula in the cell</param>
        /// <returns></returns>
        public static DataTable ToDataTable(ISheet sheet, bool firstRowAsHeader, bool showCalculatedFormulaValue)
        {
            DataTable dt = new DataTable(sheet.SheetName);

            HSSFDataFormatter formatter = new HSSFDataFormatter();
            var formulaEvaluator=sheet.Workbook.GetCreationHelper().CreateFormulaEvaluator();
            for(int i = 0; i <= sheet.LastRowNum; i++)
            {
                var row=sheet.GetRow(i);
                if(row == null)
                {
                    continue;
                }
                if(i == 0) //don't support merged cell so far
                {
                    if(firstRowAsHeader)
                    {
                        for(int j = 0; j < row.LastCellNum; j++)
                        {
                            var c = row.GetCell(j);
                            dt.Columns.Add(c == null ? "" : formatter.FormatCellValue(c));
                        }
                        continue;
                    }
                }

                DataRow dr = null!;
                for(int j = 0; j < row.LastCellNum; j++)
                {
                    if(j == 0)
                    {
                        for(int k = dt.Columns.Count; k < row.LastCellNum; k++)
                        {
                            dt.Columns.Add("Column " + k);
                        }
                        dr = dt.NewRow();
                    }
                    var c = row.GetCell(j);
                    if(c == null)
                    {
                        dr[j] = "";
                        continue;
                    }
                    switch(c.CellType)
                    {
                        case CellType.Numeric:
                            dr[j] =  c.NumericCellValue;
                            break;
                        case CellType.String:
                            dr[j] = formatter.FormatCellValue(c);
                            break;
                        case CellType.Blank:
                            dr[j] = "";
                            break;
                        case CellType.Boolean:
                            dr[j] = c.BooleanCellValue;
                            break;
                        case CellType.Formula:
                            if(showCalculatedFormulaValue)
                            {
                                var cellValue = formulaEvaluator.Evaluate(c);
                                switch(cellValue.CellType)
                                {
                                    case CellType.Numeric:
                                        dr[j] = cellValue.NumberValue;
                                        break;
                                    case CellType.String:
                                        dr[j] = cellValue.StringValue;
                                        break;
                                    case CellType.Boolean:
                                        dr[j] = cellValue.BooleanValue;
                                        break;
                                    case CellType.Error:
                                        if(c.ErrorCellValue== FormulaError.NULL.Code)
                                            dr[j] = "#NULL!";
                                        else if(c.ErrorCellValue == FormulaError.DIV0.Code)
                                            dr[j] = "#DIV/0!";
                                        else if(c.ErrorCellValue == FormulaError.NUM.Code)
                                            dr[j] = "#NUM!";
                                        else if(c.ErrorCellValue == FormulaError.NAME.Code)
                                            dr[j] = "#NAME!";
                                        break;
                                    case CellType.Blank:
                                        dr[j] = "";
                                        break;
                                }
                            }
                            else
                                dr[j] = c.CellFormula;
                            break;
                    }
                }
                dt.Rows.Add(dr);
            }
            return dt;
        }
    }
}

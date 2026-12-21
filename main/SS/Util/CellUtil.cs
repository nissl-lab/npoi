/* ====================================================================
   Licensed to the Apache Software Foundation (ASF) under one or more
   contributor license agreements.  See the NOTICE file distributed with
   this work for additional information regarding copyright ownership.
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
    using System;
    using System.Collections.Generic;
    using NPOI.SS.UserModel;
    using NPOI.Util;


    /**
     * Various utility functions that make working with a cells and rows easier. The various methods
     * that deal with style's allow you to create your CellStyles as you need them. When you apply a
     * style change to a cell, the code will attempt to see if a style already exists that meets your
     * needs. If not, then it will create a new style. This is to prevent creating too many styles.
     * there is an upper limit in Excel on the number of styles that can be supported.
     *
     *@author Eric Pugh epugh@upstate.com
     *@author (secondary) Avinash Kewalramani akewalramani@accelrys.com
     */
    public class CellUtil
    {
        public const string ALIGNMENT = "alignment";
        public const string BORDER_BOTTOM = "borderBottom";
        public const string BORDER_DIAGONAL = "borderDiagonal";
        public const string BORDER_LEFT = "borderLeft";
        public const string BORDER_RIGHT = "borderRight";
        public const string BORDER_TOP = "borderTop";
        public const string BOTTOM_BORDER_COLOR = "bottomBorderColor";
        public const string DATA_FORMAT = "dataFormat";
        public const string FILL_BACKGROUND_COLOR = "fillBackgroundColor";
        public const string FILL_FOREGROUND_COLOR = "fillForegroundColor";
        public const string FILL_PATTERN = "fillPattern";
        public const string FONT = "font";
        public const string HIDDEN = "hidden";
        public const string INDENTION = "indention";
        public const string LEFT_BORDER_COLOR = "leftBorderColor";
        public const string LOCKED = "locked";
        public const string RIGHT_BORDER_COLOR = "rightBorderColor";
        public const string ROTATION = "rotation";
        public const string SHRINK_TO_FIT = "shrinkToFit";
        public const string TOP_BORDER_COLOR = "topBorderColor";
        public const string VERTICAL_ALIGNMENT = "verticalAlignment";
        public const string WRAP_TEXT = "wrapText";

        private static readonly HashSet<string> shortValues =
        [
            BOTTOM_BORDER_COLOR,
            LEFT_BORDER_COLOR,
            RIGHT_BORDER_COLOR,
            TOP_BORDER_COLOR,
            FILL_FOREGROUND_COLOR,
            FILL_BACKGROUND_COLOR,
            INDENTION,
            DATA_FORMAT,
            ROTATION
        ];

        private static readonly HashSet<string> intValues = [FONT];

        private static readonly HashSet<string> booleanValues = [LOCKED, HIDDEN, WRAP_TEXT];

        private static readonly HashSet<string> borderTypeValues =
        [
            BORDER_BOTTOM, BORDER_LEFT, BORDER_RIGHT, BORDER_TOP
        ];

        private static readonly UnicodeMapping[] unicodeMappings;

        private sealed class UnicodeMapping
        {
            public readonly string entityName;
            public readonly string resolvedValue;

            public UnicodeMapping(string pEntityName, string pResolvedValue)
            {
                entityName = "&" + pEntityName + ";";
                resolvedValue = pResolvedValue;
            }
        }

        /// <summary>
        /// Controls whether the per-workbook style cache is used in
        /// <see cref="SetCellStyleProperties"/>.  Defaults to <c>true</c>.
        /// Set to <c>false</c> for benchmarking or diagnostic purposes only.
        /// </summary>
        public static bool UseStyleCache { get; set; } = true;

        private CellUtil()
        {
            // no instances of this class
        }

        public static ICell CopyCell(IRow row, int sourceIndex, int targetIndex)
        {
            // Grab a copy of the old/new cell
            ICell oldCell = row.GetCell(sourceIndex);

            // If the old cell is null jump to next cell
            if (oldCell == null)
            {
                return null;
            }

            ICell newCell = row.GetCell(targetIndex);
            if (newCell == null) //not exist
            {
                newCell = row.CreateCell(targetIndex);
            }
            else
            {
                //TODO:shift cells                
            }

            return CopyCell(oldCell, newCell, sourceIndex, targetIndex);
        }
        public static void CopyCell(ICell srcCell, ICell destCell, CellCopyPolicy policy)
        {
            // Copy cell value (cell type is updated implicitly)
            if(policy.IsCopyCellValue)
            {
                if(srcCell != null)
                {
                    CellType copyCellType = srcCell.CellType;
                    if(copyCellType == CellType.Formula && !policy.IsCopyCellFormula)
                    {
                        // Copy formula result as value
                        // FIXME: Cached value may be stale
                        copyCellType = srcCell.CachedFormulaResultType;
                    }
                    switch(copyCellType)
                    {
                        case CellType.Numeric:
                            // DataFormat is not copied unless policy.isCopyCellStyle is true
                            if(!policy.IsCopyCellStyle&& DateUtil.IsCellDateFormatted(srcCell))
                            {
                                destCell.SetCellValue((DateTime) srcCell.DateCellValue);
                            }
                            else
                            {
                                destCell.SetCellValue(srcCell.NumericCellValue);
                            }
                            break;
                        case CellType.String:
                            destCell.SetCellValue(srcCell.StringCellValue);
                            break;
                        case CellType.Formula:
                            destCell.SetCellFormula(srcCell.CellFormula);
                            break;
                        case CellType.Blank:
                            destCell.SetBlank();
                            break;
                        case CellType.Boolean:
                            destCell.SetCellValue(srcCell.BooleanCellValue);
                            break;
                        case CellType.Error:
                            destCell.SetCellErrorValue(srcCell.ErrorCellValue);
                            break;
                        default:
                            throw new ArgumentException("Invalid cell type " + srcCell.CellType);
                    }
                }
                else
                { //srcCell is null
                    destCell.SetBlank();
                }
            }

            // Copy CellStyle
            if(policy.IsCopyCellStyle)
            {
                if(srcCell != null)
                {
                    destCell.CellStyle = (srcCell.CellStyle);
                }
                else
                {
                    // clear cell style
                    destCell.CellStyle = (null);
                }
            }


            if(policy.IsMergeHyperlink)
            {
                // if srcCell doesn't have a hyperlink and destCell has a hyperlink, don't clear destCell's hyperlink
                IHyperlink srcHyperlink = srcCell.Hyperlink;
                if(srcHyperlink != null)
                {
                    destCell.Hyperlink = srcHyperlink.Copy();
                }
            }
            else if(policy.IsCopyHyperlink)
            {
                // overwrite the hyperlink at dest cell with srcCell's hyperlink
                // if srcCell doesn't have a hyperlink, clear the hyperlink (if one exists) at destCell
                if(srcCell == null || srcCell.Hyperlink == null)
                {
                    destCell.Hyperlink = (null);
                }
                else
                {
                    destCell.Hyperlink = srcCell.Hyperlink.Copy();
                }
            }
        }
        public static ICell CopyCell(IColumn column, int sourceIndex, int targetIndex)
        {
            // Grab a copy of the old/new cell
            ICell oldCell = column.GetCell(sourceIndex);

            // If the old cell is null jump to next cell
            if (oldCell == null)
            {
                return null;
            }

            ICell newCell = column.GetCell(targetIndex);
            if (newCell == null) //not exist
            {
                newCell = column.CreateCell(targetIndex);
            }
            else
            {
                //TODO:shift cells                
            }

            return CopyCell(oldCell, newCell, sourceIndex, targetIndex);
        }


        private static ICell CopyCell(ICell oldCell, ICell newCell, int sourceIndex, int targetIndex)
        {
            if (sourceIndex == targetIndex)
                throw new ArgumentException("sourceIndex and targetIndex cannot be same");
            
            // Copy style from old cell and apply to new cell
            if (oldCell.CellStyle != null)
            {
                newCell.CellStyle = oldCell.CellStyle;
            }
            // If there is a cell comment, copy
            if (oldCell.CellComment != null)
            {
                newCell.CellComment = oldCell.CellComment;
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
            return newCell;
        }

        /**
         * Get a row from the spreadsheet, and create it if it doesn't exist.
         *
         *@param rowIndex The 0 based row number
         *@param sheet The sheet that the row is part of.
         *@return The row indicated by the rowCounter
         */
        public static IRow GetRow(int rowIndex, ISheet sheet)
        {
            IRow row = sheet.GetRow(rowIndex);
            if (row == null)
            {
                row = sheet.CreateRow(rowIndex);
            }
            return row;
        }

        /**
         * Get a specific cell from a row. If the cell doesn't exist, then create it.
         *
         *@param row The row that the cell is part of
         *@param columnIndex The column index that the cell is in.
         *@return The cell indicated by the column.
         */
        public static ICell GetCell(IRow row, int columnIndex)
        {
            ICell cell = row.GetCell(columnIndex);

            if (cell == null)
            {
                cell = row.CreateCell(columnIndex);
            }
            return cell;
        }

        /**
         * Creates a cell, gives it a value, and applies a style if provided
         *
         * @param  row     the row to create the cell in
         * @param  column  the column index to create the cell in
         * @param  value   The value of the cell
         * @param  style   If the style is not null, then set
         * @return         A new Cell
         */
        public static ICell CreateCell(IRow row, int column, String value, ICellStyle style)
        {
            ICell cell = GetCell(row, column);

            cell.SetCellValue(cell.Row.Sheet.Workbook.GetCreationHelper()
                    .CreateRichTextString(value));
            if (style != null)
            {
                cell.CellStyle = style;
            }
            return cell;
        }

        /**
         * Create a cell, and give it a value.
         *
         *@param  row     the row to create the cell in
         *@param  column  the column index to create the cell in
         *@param  value   The value of the cell
         *@return         A new Cell.
         */
        public static ICell CreateCell(IRow row, int column, String value)
        {
            return CreateCell(row, column, value, null);
        }

        /**
         * Take a cell, and align it.
         * 
         * This is superior to cell.getCellStyle().setAlignment(align) because
         * this method will not modify the CellStyle object that may be referenced
         * by multiple cells. Instead, this method will search for existing CellStyles
         * that match the desired CellStyle, creating a new CellStyle with the desired
         * style if no match exists.
         *
         * @param cell the cell to set the alignment for
         * @param align the horizontal alignment to use.
         *
         * @see HorizontalAlignment for alignment options
         * @since POI 3.15 beta 3
         */
        public static void SetAlignment(ICell cell, HorizontalAlignment align)
        {
            SetCellStyleProperty(cell, ALIGNMENT, align);
        }

        /**
         * Take a cell, and vertically align it.
         * 
         * This is superior to cell.getCellStyle().setVerticalAlignment(align) because
         * this method will not modify the CellStyle object that may be referenced
         * by multiple cells. Instead, this method will search for existing CellStyles
         * that match the desired CellStyle, creating a new CellStyle with the desired
         * style if no match exists.
         *
         * @param cell the cell to set the alignment for
         * @param align the vertical alignment to use.
         *
         * @see VerticalAlignment for alignment options
         * @since POI 3.15 beta 3
         */
        public static void SetVerticalAlignment(ICell cell, VerticalAlignment align)
        {
            SetCellStyleProperty(cell, VERTICAL_ALIGNMENT, align);
        }

        /**
         * Take a cell, and apply a font to it
         *
         * @param cell the cell to set the alignment for
         * @param font The Font that you want to set.
         * @throws IllegalArgumentException if <tt>font</tt> and <tt>cell</tt> do not belong to the same workbook
         */
        public static void SetFont(ICell cell, IFont font)
        {
            // Check if font belongs to workbook
            IWorkbook wb = cell.Sheet.Workbook;
            short fontIndex = font.Index;
            if (!wb.GetFontAt(fontIndex).Equals(font))
            {
                throw new ArgumentException("Font does not belong to this workbook");
            }

            // Check if cell belongs to workbook
            // (checked in setCellStyleProperty)

            SetCellStyleProperty(cell, FONT, fontIndex);
        }

        /**
         * <p>This method attempts to find an existing CellStyle that matches the <code>cell</code>'s 
         * current style plus styles properties in <code>properties</code>. A new style is created if the
         * workbook does not contain a matching style.</p>
         * 
         * <p>Modifies the cell style of <code>cell</code> without affecting other cells that use the
         * same style.</p>
         * 
         * <p>This is necessary because Excel has an upper limit on the number of styles that it supports.</p>
         * 
         * <p>This function is more efficient than multiple calls to
         * {@link #setCellStyleProperty(org.apache.poi.ss.usermodel.Cell, org.apache.poi.ss.usermodel.Workbook, String, Object)}
         * if adding multiple cell styles.</p>
         * 
         * <p>For performance reasons, if this is the only cell in a workbook that uses a cell style,
         * this method does NOT remove the old style from the workbook.
         * <!-- NOT IMPLEMENTED: Unused styles should be
         * pruned from the workbook with [@link #removeUnusedCellStyles(Workbook)] or
         * [@link #removeStyleFromWorkbookIfUnused(CellStyle, Workbook)]. -->
         * </p>
         *
         * @param cell The cell to change the style of
         * @param properties The properties to be added to a cell style, as {propertyName: propertyValue}.
         * @since POI 3.14 beta 2
         */
        public static void SetCellStyleProperties(ICell cell, Dictionary<String, Object> properties, bool cloneExistingStyles=false)
        {
            IWorkbook workbook = cell.Sheet.Workbook;
            ICellStyle originalStyle = cell.CellStyle;

            Dictionary<string, object> values = GetFormatProperties(originalStyle);
            PutAll(properties, values);

            ICellStyle newStyle;

            if (UseStyleCache)
            {
                // O(1) cache-backed path.
                StyleKey desiredKey = StyleKey.FromPropertyMap(values);
                StyleCache cache = StyleCache.ForWorkbook(workbook);

                if (cache.TryGet(in desiredKey, out newStyle))
                {
                    cell.CellStyle = newStyle;   // cache hit — no allocation
                    return;
                }

                // Cache miss: materialise the ICellStyle only now.
                newStyle = workbook.CreateCellStyle();
                if (cloneExistingStyles)
                {
                    newStyle.CloneStyleFrom(originalStyle);
                }
                SetFormatProperties(newStyle, workbook, values);
                cache.Register(in desiredKey, newStyle);
            }
            else
            {
                // Legacy O(n) path: linear scan over all workbook styles.
                newStyle = null;
                int numberCellStyles = workbook.NumCellStyles;
                for (int i = 0; i < numberCellStyles; i++)
                {
                    ICellStyle wbStyle = workbook.GetCellStyleAt(i);
                    Dictionary<string, object> wbStyleMap = GetFormatProperties(wbStyle);
                    if (DictionaryEqual(wbStyleMap, values, null))
                    {
                        newStyle = wbStyle;
                        break;
                    }
                }

                if (newStyle == null)
                {
                    newStyle = workbook.CreateCellStyle();
                    if (cloneExistingStyles)
                    {
                        newStyle.CloneStyleFrom(originalStyle);
                    }
                    SetFormatProperties(newStyle, workbook, values);
                }
            }

            cell.CellStyle = newStyle;
        }
        public static bool DictionaryEqual<TKey, TValue>(IDictionary<TKey, TValue> first, 
            IDictionary<TKey, TValue> second, IEqualityComparer<TValue> valueComparer)
        {
            if (first == second) return true;
            if ((first == null) || (second == null)) return false;
            if (first.Count != second.Count) return false;

            valueComparer = valueComparer ?? EqualityComparer<TValue>.Default;

            foreach (var kvp in first)
            {
                TValue secondValue;
                if (!second.TryGetValue(kvp.Key, out secondValue)) return false;
                if (!valueComparer.Equals(kvp.Value, secondValue)) return false;
            }
            return true;
        }
        /**
         * <p>This method attempts to find an existing CellStyle that matches the <code>cell</code>'s
         * current style plus a single style property <code>propertyName</code> with value
         * <code>propertyValue</code>.
         * A new style is created if the workbook does not contain a matching style.</p>
         * 
         * <p>Modifies the cell style of <code>cell</code> without affecting other cells that use the
         * same style.</p>
         * 
         * <p>If setting more than one cell style property on a cell, use
         * {@link #setCellStyleProperties(org.apache.poi.ss.usermodel.Cell, Map)},
         * which is faster and does not add unnecessary intermediate CellStyles to the workbook.</p>
         * 
         * @param cell The cell that is to be changed.
         * @param propertyName The name of the property that is to be changed.
         * @param propertyValue The value of the property that is to be changed.
         */
        public static void SetCellStyleProperty(ICell cell, String propertyName, Object propertyValue)
        {
            Dictionary<String, Object> values = new Dictionary<string, object>() { { propertyName, propertyValue } };
            SetCellStyleProperties(cell, values);
        }


        /**
         * Copies the entries in src to dest, using the preferential data type
         * so that maps can be compared for equality
         *
         * @param src the property map to copy from (read-only)
         * @param dest the property map to copy into
         * @since POI 3.15 beta 3
         */
        private static void PutAll(Dictionary<String, Object> src, Dictionary<String, Object> dest)
        {
            foreach (String key in src.Keys)
            {
                if (shortValues.Contains(key))
                {
                    dest[key] = GetShort(src, key);
                }
                else if (intValues.Contains(key))
                {
                    dest[key] = GetInt(src, key);
                }
                else if (booleanValues.Contains(key))
                {
                    dest[key] = GetBoolean(src, key);
                }
                else if (borderTypeValues.Contains(key))
                {
                    dest[key] = GetBorderStyle(src, key);
                }
                else if (ALIGNMENT.Equals(key))
                {
                    dest[key] = GetHorizontalAlignment(src, key);
                }
                else if (VERTICAL_ALIGNMENT.Equals(key))
                {
                    dest[key] = GetVerticalAlignment(src, key);
                }
                else if (FILL_PATTERN.Equals(key))
                {
                    dest[key] = GetFillPattern(src, key);
                }
                else
                {
                    //if (log.check(POILogger.INFO))
                    //{
                    //    log.log(POILogger.INFO, "Ignoring unrecognized CellUtil format properties key: " + key);
                    //}
                }
            }
        }

        // An unset XSSF color and an explicit automatic color both return index 64.
        // Keep them distinct when matching existing styles and applying new ones.
        internal static short? GetFillForegroundColor(ICellStyle style)
        {
            short index = style.FillForegroundColor;
            return index == IndexedColors.Automatic.Index && style.FillForegroundColorColor == null ? (short?)null : index;
        }

        internal static short? GetFillBackgroundColor(ICellStyle style)
        {
            short index = style.FillBackgroundColor;
            return index == IndexedColors.Automatic.Index && style.FillBackgroundColorColor == null ? (short?)null : index;
        }

        internal static short? GetFillColor(Dictionary<string, object> properties, string name)
        {
            return properties.TryGetValue(name, out object color) ? color as short? : null;
        }

        /**
         * Returns a map containing the format properties of the given cell style.
         * The returned map is not tied to <code>style</code>, so subsequent changes
         * to <code>style</code> will not modify the map, and changes to the returned
         * map will not modify the cell style. The returned map is mutable.
         * @param style cell style
         * @return map of format properties (String -> Object)
         * @see #setFormatProperties(org.apache.poi.ss.usermodel.CellStyle, org.apache.poi.ss.usermodel.Workbook, java.util.Map)
         */
        private static Dictionary<String, Object> GetFormatProperties(ICellStyle style)
        {
            if (style == null)
            {
                return new Dictionary<String, Object>();
            }

            Dictionary<String, Object> properties = new Dictionary<String, Object>();
            Put(properties, ALIGNMENT, style.Alignment);
            Put(properties, VERTICAL_ALIGNMENT, style.VerticalAlignment);
            Put(properties, BORDER_BOTTOM, style.BorderBottom);
            Put(properties, BORDER_LEFT, style.BorderLeft);
            Put(properties, BORDER_RIGHT, style.BorderRight);
            Put(properties, BORDER_TOP, style.BorderTop);
            Put(properties, BOTTOM_BORDER_COLOR, style.BottomBorderColor);
            Put(properties, DATA_FORMAT, style.DataFormat);
            Put(properties, FILL_PATTERN, style.FillPattern);
            Put(properties, FILL_FOREGROUND_COLOR, GetFillForegroundColor(style));
            Put(properties, FILL_BACKGROUND_COLOR, GetFillBackgroundColor(style));
            Put(properties, FONT, (int)style.FontIndex);
            Put(properties, HIDDEN, style.IsHidden);
            Put(properties, INDENTION, style.Indention);
            Put(properties, LEFT_BORDER_COLOR, style.LeftBorderColor);
            Put(properties, LOCKED, style.IsLocked);
            Put(properties, RIGHT_BORDER_COLOR, style.RightBorderColor);
            Put(properties, ROTATION, style.Rotation);
            //Put(properties, SHRINK_TO_FIT, style.ShrinkToFit);
            Put(properties, TOP_BORDER_COLOR, style.TopBorderColor);
            Put(properties, WRAP_TEXT, style.WrapText);
            return properties;
        }

        /**
         * Sets the format properties of the given style based on the given map.
         *
         * @param style cell style
         * @param workbook parent workbook
         * @param properties map of format properties (String -> Object)
         * @see #getFormatProperties(CellStyle)
         */
        private static void SetFormatProperties(ICellStyle style, IWorkbook workbook, Dictionary<String, Object> properties)
        {
            style.Alignment = GetHorizontalAlignment(properties, ALIGNMENT);
            style.VerticalAlignment = GetVerticalAlignment(properties, VERTICAL_ALIGNMENT);
            style.BorderBottom = GetBorderStyle(properties, BORDER_BOTTOM);
            style.BorderLeft = GetBorderStyle(properties, BORDER_LEFT);
            style.BorderRight = GetBorderStyle(properties, BORDER_RIGHT);
            style.BorderTop = GetBorderStyle(properties, BORDER_TOP);
            style.BottomBorderColor = GetShort(properties, BOTTOM_BORDER_COLOR);
            style.DataFormat = GetShort(properties, DATA_FORMAT);
            style.FillPattern = GetFillPattern(properties, FILL_PATTERN);
            if (GetFillColor(properties, FILL_FOREGROUND_COLOR) is short foreground)
            {
                style.FillForegroundColor = foreground;
            }
            if (GetFillColor(properties, FILL_BACKGROUND_COLOR) is short background)
            {
                style.FillBackgroundColor = background;
            }
            style.SetFont(workbook.GetFontAt(GetShort(properties, FONT)));
            style.IsHidden = GetBoolean(properties, HIDDEN);
            style.Indention = GetShort(properties, INDENTION);
            style.LeftBorderColor = GetShort(properties, LEFT_BORDER_COLOR);
            style.IsLocked = GetBoolean(properties, LOCKED);
            style.RightBorderColor = GetShort(properties, RIGHT_BORDER_COLOR);
            style.Rotation = GetShort(properties, ROTATION);
            //style.ShrinkToFit = GetBoolean(properties, SHRINK_TO_FIT);
            style.TopBorderColor = GetShort(properties, TOP_BORDER_COLOR);
            style.WrapText = GetBoolean(properties, WRAP_TEXT);
        }

        /**
         * Utility method that returns the named short value form the given map.
         * 
         * @param properties map of named properties (String -> Object)
         * @param name property name
         * @return zero if the property does not exist, or is not a {@link Short}.
         */
        internal static short GetShort(Dictionary<String, Object> properties, String name)
        {
            if (!properties.TryGetValue(name, out var value) || value == null)
            {
                return 0;
            }
            short result = 0;
            if (short.TryParse(value.ToString(), out result))
                return result;
            return 0;
        }

        /**
         * Utility method that returns the named int value from the given map.
         *
         * @param properties map of named properties (String -> Object)
         * @param name property name
         * @return zero if the property does not exist, or is not a {@link Integer}
         *         otherwise the property value
         */
        internal static int GetInt(Dictionary<String, Object> properties, String name)
        {
            if (!properties.TryGetValue(name, out var value))
            {
                return 0;
            }
            if (Number.IsNumber(value))
            {
                return int.Parse(value.ToString());
            }
            return 0;
        }

        /**
         * Utility method that returns the named BorderStyle value form the given map.
         *
         * @param properties map of named properties (String -> Object)
         * @param name property name
         * @return Border style if set, otherwise {@link BorderStyle#NONE}
         */
        internal static BorderStyle GetBorderStyle(Dictionary<String, Object> properties, String name)
        {
            if (!properties.TryGetValue(name, out var value))
            {
                return BorderStyle.None;
            }
            BorderStyle border;
            if (value is BorderStyle style)
            {
                border = style;
            }
            // @deprecated 3.15 beta 2. getBorderStyle will only work on BorderStyle enums instead of codes in the future.
            else if (value is short || value is int)
            {
                //if (log.check(POILogger.WARN))
                //{
                //    log.log(POILogger.WARN, "Deprecation warning: CellUtil properties map uses Short values for "
                //            + name + ". Should use BorderStyle enums instead.");
                //}
                short code = short.Parse(value.ToString());
                border = (BorderStyle)code;
            }
            else if (value == null)
            {
                border = BorderStyle.None;
            }
            else
            {
                throw new RuntimeException("Unexpected border style class. Must be BorderStyle or Short (deprecated).");
            }
            return border;
        }

        /**
         * Utility method that returns the named FillPattern value from the given map.
         *
         * @param properties map of named properties (String -> Object)
         * @param name property name
         * @return FillPattern style if set, otherwise {@link FillPattern#NO_FILL}
         * @since POI 3.15 beta 3
         */
        internal static FillPattern GetFillPattern(Dictionary<String, Object> properties, String name)
        {
            if (!properties.TryGetValue(name, out var value))
            {
                return FillPattern.NoFill;
            }
            FillPattern pattern;
            if (value is FillPattern fillPattern)
            {
                pattern = fillPattern;
            }
            // @deprecated 3.15 beta 2. getFillPattern will only work on FillPattern enums instead of codes in the future.
            else if (value is short code)
            {
                //if (log.check(POILogger.WARN))
                //{
                //    log.log(POILogger.WARN, "Deprecation warning: CellUtil properties map uses Short values for "
                //            + name + ". Should use FillPattern enums instead.");
                //}
                pattern = (FillPattern)code;
            }
            else if (value == null)
            {
                pattern = FillPattern.NoFill;
            }
            else
            {
                throw new RuntimeException("Unexpected fill pattern style class. Must be FillPattern or Short (deprecated).");
            }
            return pattern;
        }

        /**
         * Utility method that returns the named HorizontalAlignment value from the given map.
         *
         * @param properties map of named properties (String -> Object)
         * @param name property name
         * @return HorizontalAlignment style if set, otherwise {@link HorizontalAlignment#GENERAL}
         * @since POI 3.15 beta 3
         */
        internal static HorizontalAlignment GetHorizontalAlignment(Dictionary<String, Object> properties, String name)
        {
            if (!properties.TryGetValue(name, out var value))
            {
                return HorizontalAlignment.General;
            }
            HorizontalAlignment align;
            if (value is HorizontalAlignment alignment)
            {
                align = alignment;
            }
            // @deprecated 3.15 beta 2. getHorizontalAlignment will only work on HorizontalAlignment enums instead of codes in the future.
            else if (value is short code)
            {
                //if (log.check(POILogger.WARN))
                //{
                //    log.log(POILogger.WARN, "Deprecation warning: CellUtil properties map used a Short value for "
                //            + name + ". Should use HorizontalAlignment enums instead.");
                //}
                align = (HorizontalAlignment)code;
            }
            else if (value == null)
            {
                align = HorizontalAlignment.General;
            }
            else
            {
                throw new RuntimeException("Unexpected horizontal alignment style class. Must be HorizontalAlignment or Short (deprecated).");
            }
            return align;
        }

        /**
         * Utility method that returns the named VerticalAlignment value from the given map.
         *
         * @param properties map of named properties (String -> Object)
         * @param name property name
         * @return VerticalAlignment style if set, otherwise {@link VerticalAlignment#BOTTOM}
         * @since POI 3.15 beta 3
         */
        internal static VerticalAlignment GetVerticalAlignment(Dictionary<String, Object> properties, String name)
        {
            if (!properties.TryGetValue(name, out var value))
            {
                return VerticalAlignment.Bottom;
            }
            VerticalAlignment align;
            if (value is VerticalAlignment alignment)
            {
                align = alignment;
            }
            // @deprecated 3.15 beta 2. getVerticalAlignment will only work on VerticalAlignment enums instead of codes in the future.
            else if (value is short code)
            {
                //if (log.check(POILogger.WARN))
                //{
                //    log.log(POILogger.WARN, "Deprecation warning: CellUtil properties map used a Short value for "
                //            + name + ". Should use VerticalAlignment enums instead.");
                //}
                align = (VerticalAlignment)code;
            }
            else if (value == null)
            {
                align = VerticalAlignment.Bottom;
            }
            else
            {
                throw new RuntimeException("Unexpected vertical alignment style class. Must be VerticalAlignment or Short (deprecated).");
            }
            return align;
        }

        /**
         * Utility method that returns the named boolean value form the given map.
         *
         * @param properties map of properties (String -> Object)
         * @param name property name
         * @return false if the property does not exist, or is not a {@link Boolean}.
         */
        internal static bool GetBoolean(Dictionary<String, Object> properties, String name)
        {
            if (!properties.TryGetValue(name, out var value) || value == null)
            {
                return false;
            }
            bool result = false;
            if (bool.TryParse(value.ToString(), out result))
                return result;

            return false;
        }
        /**
         * Utility method that puts the given value to the given map.
         *
         * @param properties map of properties (String -> Object)
         * @param name property name
         * @param value property value
         */
        private static void Put(Dictionary<String, Object> properties, String name, Object value)
        {
            properties[name] = value;
        }


        /**
         *  Looks for text in the cell that should be unicode, like an alpha and provides the
         *  unicode version of it.
         *
         *@param  cell  The cell to check for unicode values
         *@return       translated to unicode
         */
        public static ICell TranslateUnicodeValues(ICell cell)
        {
            String s = cell.RichStringCellValue.String;
            bool foundUnicode = false;
            String lowerCaseStr = s.ToLower();

            foreach (UnicodeMapping entry in unicodeMappings)
            {
                String key = entry.entityName;
                if (lowerCaseStr.Contains(key))
                {
                    s = s.Replace(key, entry.resolvedValue);
                    foundUnicode = true;
                }
            }
            if (foundUnicode)
            {
                cell.SetCellValue(cell.Row.Sheet.Workbook.GetCreationHelper()
                        .CreateRichTextString(s));
            }
            return cell;
        }

        static CellUtil()
        {
            unicodeMappings = new UnicodeMapping[] {
            um("alpha",   "\u03B1" ),
            um("beta",    "\u03B2" ),
            um("gamma",   "\u03B3" ),
            um("delta",   "\u03B4" ),
            um("epsilon", "\u03B5" ),
            um("zeta",    "\u03B6" ),
            um("eta",     "\u03B7" ),
            um("theta",   "\u03B8" ),
            um("iota",    "\u03B9" ),
            um("kappa",   "\u03BA" ),
            um("lambda",  "\u03BB" ),
            um("mu",      "\u03BC" ),
            um("nu",      "\u03BD" ),
            um("xi",      "\u03BE" ),
            um("omicron", "\u03BF" ),
        };
        }

        private static UnicodeMapping um(String entityName, String resolvedValue)
        {
            return new UnicodeMapping(entityName, resolvedValue);
        }
    }
}

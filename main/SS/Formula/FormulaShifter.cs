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

using System;

using NPOI.SS.Formula.PTG;

using Cysharp.Text;

namespace NPOI.SS.Formula
{
    /**
     * @author Josh Micich
     */
    public class FormulaShifter
    {
        private enum ShiftMode
        {
            RowMove,
            RowCopy,
            SheetMove,
            ColumnMove,
            ColumnCopy
        }
        /// <summary>
        /// Extern sheet index of sheet where moving is occurring
        /// </summary>
        private readonly int _externSheetIndex;
        /// <summary>
        /// Sheet name of the sheet where moving is occurring, used for 
        /// updating XSSF style 3D references on row shifts.
        /// </summary>
        private readonly string _sheetName;
        private readonly int _firstMovedIndex;
        private readonly int _lastMovedIndex;
        private readonly int _amountToMove;
        private readonly int _srcSheetIndex;
        private readonly int _dstSheetIndex;
        private readonly SpreadsheetVersion _version;
        private readonly ShiftMode _mode;

        /// <summary>
        /// Create an instance for Shifting row. For example, this will be 
        /// called on <see cref="HSSF.UserModel.HSSFSheet.ShiftRows"/>
        /// </summary>
        /// <param name="externSheetIndex"></param>
        /// <param name="sheetName"></param>
        /// <param name="firstMovedIndex"></param>
        /// <param name="lastMovedIndex"></param>
        /// <param name="amountToMove"></param>
        /// <param name="mode"></param>
        /// <param name="version"></param>
        /// <exception cref="ArgumentException"></exception>
        private FormulaShifter(
            int externSheetIndex, 
            string sheetName, 
            int firstMovedIndex, 
            int lastMovedIndex, 
            int amountToMove,
            ShiftMode mode, SpreadsheetVersion version)
        {
            if (amountToMove == 0)
            {
                throw new ArgumentException("amountToMove must not be zero");
            }

            if (firstMovedIndex > lastMovedIndex)
            {
                throw new ArgumentException("firstMovedIndex, lastMovedIndex " +
                    "out of order");
            }

            _externSheetIndex = externSheetIndex;
            _sheetName = sheetName;
            _firstMovedIndex = firstMovedIndex;
            _lastMovedIndex = lastMovedIndex;
            _amountToMove = amountToMove;
            _mode = mode;
            _version = version;

            _srcSheetIndex = _dstSheetIndex = -1;
        }

        /// <summary>
        /// Create an instance for shifting sheets. For example, this will be 
        /// called on <see cref="HSSF.UserModel.HSSFWorkbook.SetSheetOrder"/>
        /// </summary>
        /// <param name="srcSheetIndex"></param>
        /// <param name="dstSheetIndex"></param>
        private FormulaShifter(int srcSheetIndex, int dstSheetIndex)
        {
            _externSheetIndex = 
                _firstMovedIndex = 
                _lastMovedIndex = 
                _amountToMove = -1;
            _sheetName = null;
            _version = null;

            _srcSheetIndex = srcSheetIndex;
            _dstSheetIndex = dstSheetIndex;
            _mode = ShiftMode.SheetMove;
        }

        [Obsolete("To be removed NPOI 2.8. deprecated As of 3.14 beta 1 (November 2015), replaced by CreateForRowShift(int, String, int, int, int, SpreadsheetVersion)")]
        public static FormulaShifter CreateForRowShift(
            int externSheetIndex,
            string sheetName,
            int firstMovedRowIndex,
            int lastMovedRowIndex,
            int numberOfRowsToMove)
        {
            return CreateForRowShift(
                externSheetIndex,
                sheetName,
                firstMovedRowIndex,
                lastMovedRowIndex,
                numberOfRowsToMove,
                SpreadsheetVersion.EXCEL97);
        }

        public static FormulaShifter CreateForRowShift(
            int externSheetIndex,
            string sheetName,
            int firstMovedRowIndex,
            int lastMovedRowIndex,
            int numberOfRowsToMove,
            SpreadsheetVersion version)
        {
            return new FormulaShifter(
                externSheetIndex,
                sheetName,
                firstMovedRowIndex,
                lastMovedRowIndex,
                numberOfRowsToMove,
                ShiftMode.RowMove,
                version);
        }

        public static FormulaShifter CreateForRowCopy(
            int externSheetIndex,
            string sheetName,
            int firstMovedRowIndex,
            int lastMovedRowIndex,
            int numberOfRowsToMove,
            SpreadsheetVersion version)
        {
            return new FormulaShifter(
                externSheetIndex,
                sheetName,
                firstMovedRowIndex,
                lastMovedRowIndex,
                numberOfRowsToMove,
                ShiftMode.RowCopy,
                version);
        }

        public static FormulaShifter CreateForColumnShift(
            int externSheetIndex,
            string sheetName,
            int firstMovedColumnIndex,
            int lastMovedColumnIndex,
            int numberOfColumnsToMove,
            SpreadsheetVersion version)
        {
            return new FormulaShifter(
                externSheetIndex,
                sheetName,
                firstMovedColumnIndex,
                lastMovedColumnIndex,
                numberOfColumnsToMove,
                ShiftMode.ColumnMove,
                version);
        }

        public static FormulaShifter CreateForColumnCopy(
            int externSheetIndex,
            string sheetName,
            int firstMovedColumnIndex,
            int lastMovedColumnIndex,
            int numberOfColumnsToMove,
            SpreadsheetVersion version)
        {
            return new FormulaShifter(
                externSheetIndex,
                sheetName,
                firstMovedColumnIndex,
                lastMovedColumnIndex,
                numberOfColumnsToMove,
                ShiftMode.ColumnCopy,
                version);
        }

        public static FormulaShifter CreateForSheetShift(
            int srcSheetIndex, 
            int dstSheetIndex)
        {
            return new FormulaShifter(srcSheetIndex, dstSheetIndex);
        }
        public override string ToString()
        {
            using var sb = ZString.CreateStringBuilder();

            sb.Append(GetType().Name);
            sb.Append(" [");
            sb.Append(_firstMovedIndex);
            sb.Append(_lastMovedIndex);
            sb.Append(_amountToMove);
            return sb.ToString();
        }

        /// <summary>
        /// 
        /// </summary>
        /// <param name="ptgs">if necessary, will get modified by this method</param>
        /// <param name="currentExternSheetIx">the extern sheet index of the 
        /// sheet that contains the formula being adjusted</param>
        /// <returns><code>true</code> if a change was made to the formula tokens</returns>
        public bool AdjustFormula(Ptg[] ptgs, int currentExternSheetIx)
        {
            bool refsWereChanged = false;
            for (int i = 0; i < ptgs.Length; i++)
            {
                Ptg newPtg = AdjustPtg(ptgs[i], currentExternSheetIx);
                if (newPtg != null)
                {
                    refsWereChanged = true;
                    ptgs[i] = newPtg;
                }
            }

            return refsWereChanged;
        }

        private Ptg AdjustPtg(Ptg ptg, int currentExternSheetIx)
        {
            //return AdjustPtgDueToRowMove(ptg, currentExternSheetIx);
            if (ptg is Area3DPxg { StructuredReference: not null })
            {
                // refers to a table by name, not to the cells being shifted
                return null;
            }

            switch (_mode)
            {
                case ShiftMode.RowMove:
                    return AdjustPtgDueToRowMove(ptg, currentExternSheetIx);
                case ShiftMode.RowCopy:
                    // Covered Scenarios:
                    // * row copy on same sheet
                    // * row copy between different sheetsin the same workbook
                    return AdjustPtgDueToRowCopy(ptg);
                case ShiftMode.ColumnMove:
                    return AdjustPtgDueToColumnMove(ptg, currentExternSheetIx);
                case ShiftMode.ColumnCopy:
                    return AdjustPtgDueToColumnCopy(ptg);
                case ShiftMode.SheetMove:
                    return AdjustPtgDueToSheetMove(ptg);
                default:
                    throw new InvalidOperationException(
                        "Unsupported shift mode: " + _mode);
            }
        }

        /// <summary>
        /// 
        /// </summary>
        /// <param name="ptg"></param>
        /// <param name="currentExternSheetIx"></param>
        /// <returns>in-place modified ptg (if row move would cause Ptg to 
        /// change), deleted ref ptg (if row move causes an error),
        /// or null (if no Ptg change is needed)</returns>
        private Ptg AdjustPtgDueToRowMove(Ptg ptg, int currentExternSheetIx)
        {
            if (ptg is RefPtg refPtg)
            {
                if (currentExternSheetIx != _externSheetIndex)
                {
                    // local refs on other sheets are unaffected
                    return null;
                }

                return RowMoveRefPtg(refPtg);
            }

            if (ptg is Ref3DPtg rptg)
            {
                if (_externSheetIndex != rptg.ExternSheetIndex)
                {
                    // only move 3D refs that refer to the sheet with
                    // cells being moved (currentExternSheetIx is irrelevant)
                    return null;
                }

                return RowMoveRefPtg(rptg);
            }

            if (ptg is Ref3DPxg rpxg)
            {
                if (rpxg.ExternalWorkbookNumber > 0 ||
                       !_sheetName.Equals(rpxg.SheetName, StringComparison.OrdinalIgnoreCase))
                {
                    // only move 3D refs that refer to the sheet with cells
                    // being moved
                    return null;
                }

                return RowMoveRefPtg(rpxg);
            }

            if (ptg is Area2DPtgBase areaPtgBase)
            {
                if (currentExternSheetIx != _externSheetIndex)
                {
                    // local refs on other sheets are unaffected
                    return ptg;
                }

                return RowMoveAreaPtg(areaPtgBase);
            }

            if (ptg is Area3DPtg aptg)
            {
                if (_externSheetIndex != aptg.ExternSheetIndex)
                {
                    // only move 3D refs that refer to the sheet with cells
                    // being moved (currentExternSheetIx is irrelevant)
                    return null;
                }

                return RowMoveAreaPtg(aptg);
            }

            if (ptg is Area3DPxg apxg)
            {
                if (apxg.ExternalWorkbookNumber > 0 ||
                        !_sheetName.Equals(apxg.SheetName, StringComparison.OrdinalIgnoreCase))
                {
                    // only move 3D refs that refer to the sheet with cells
                    // being moved
                    return null;
                }

                return RowMoveAreaPtg(apxg);
            }

            return null;
        }

        /// <summary>
        /// 
        /// </summary>
        /// <param name="ptg"></param>
        /// <param name="currentExternSheetIx"></param>
        /// <returns>in-place modified ptg (if column move would cause Ptg to 
        /// change), deleted ref ptg (if column move causes an error),
        /// or null (if no Ptg change is needed)</returns>
        private Ptg AdjustPtgDueToColumnMove(Ptg ptg, int currentExternSheetIx)
        {
            if (ptg is RefPtg refPtg)
            {
                if (currentExternSheetIx != _externSheetIndex)
                {
                    // local refs on other sheets are unaffected
                    return null;
                }

                return ColumnMoveRefPtg(refPtg);
            }

            if (ptg is Ref3DPtg rptg)
            {
                if (_externSheetIndex != rptg.ExternSheetIndex)
                {
                    // only move 3D refs that refer to the sheet with
                    // cells being moved (currentExternSheetIx is irrelevant)
                    return null;
                }

                return ColumnMoveRefPtg(rptg);
            }

            if (ptg is Ref3DPxg rpxg)
            {
                if (rpxg.ExternalWorkbookNumber > 0 ||
                       !_sheetName.Equals(rpxg.SheetName, StringComparison.OrdinalIgnoreCase))
                {
                    // only move 3D refs that refer to the sheet with cells
                    // being moved
                    return null;
                }

                return ColumnMoveRefPtg(rpxg);
            }

            if (ptg is Area2DPtgBase areaPtgBase)
            {
                if (currentExternSheetIx != _externSheetIndex)
                {
                    // local refs on other sheets are unaffected
                    return ptg;
                }

                return ColumnMoveAreaPtg(areaPtgBase);
            }

            if (ptg is Area3DPtg aptg)
            {
                if (_externSheetIndex != aptg.ExternSheetIndex)
                {
                    // only move 3D refs that refer to the sheet with cells
                    // being moved (currentExternSheetIx is irrelevant)
                    return null;
                }

                return ColumnMoveAreaPtg(aptg);
            }

            if (ptg is Area3DPxg apxg)
            {
                if (apxg.ExternalWorkbookNumber > 0 ||
                        !_sheetName.Equals(apxg.SheetName, StringComparison.OrdinalIgnoreCase))
                {
                    // only move 3D refs that refer to the sheet with cells
                    // being moved
                    return null;
                }

                return ColumnMoveAreaPtg(apxg);
            }

            return null;
        }

        /// <summary>
        /// Call this on any ptg reference contained in a row of cells that was
        /// copied. If the ptg reference is relative, the references will be 
        /// shifted by the distance that the rows were copied. In the future 
        /// similar functions could be written due to column copying or 
        /// individual cell copying. Just make sure to only call 
        /// adjustPtgDueToRowCopy on formula cells that are copied (unless row 
        /// shifting, where references outside of the shifted region need to be
        /// updated to reflect the shift, a copy is self-contained).
        /// </summary>
        /// <param name="ptg">the ptg to shift</param>
        /// <returns>deleted ref ptg, in-place modified ptg, or null 
        /// <para>If Ptg would be shifted off the first or last row of a sheet, 
        /// return deleted ref </para>
        /// <para>If Ptg needs to be changed, modifies Ptg in-place </para>
        /// <para>If Ptg doesn't need to be changed, returns <code>null</code>
        /// </para></returns>
        private Ptg AdjustPtgDueToRowCopy(Ptg ptg)
        {
            if (ptg is RefPtg refPtg)
            {
                return RowCopyRefPtg(refPtg);
            }

            if (ptg is Ref3DPtg rptg)
            {
                return RowCopyRefPtg(rptg);
            }

            if (ptg is Ref3DPxg rpxg)
            {
                return RowCopyRefPtg(rpxg);
            }

            if (ptg is Area2DPtgBase areaPtgBase)
            {
                return RowCopyAreaPtg(areaPtgBase);
            }

            if (ptg is Area3DPtg aptg)
            {
                return RowCopyAreaPtg(aptg);
            }

            if (ptg is Area3DPxg apxg)
            {
                return RowCopyAreaPtg(apxg);
            }

            return null;
        }

        /// <summary>
        /// Call this on any ptg reference contained in a column of cells that was
        /// copied. If the ptg reference is relative, the references will be 
        /// shifted by the distance that the columns were copied. Make sure to only call 
        /// AdjustPtgDueToColumnCopy on formula cells that are copied (unless column 
        /// shifting, where references outside of the shifted region need to be
        /// updated to reflect the shift, a copy is self-contained).
        /// </summary>
        /// <param name="ptg">the ptg to shift</param>
        /// <returns>deleted ref ptg, in-place modified ptg, or null 
        /// <para>If Ptg would be shifted off the first or last row of a sheet, 
        /// return deleted ref </para>
        /// <para>If Ptg needs to be changed, modifies Ptg in-place </para>
        /// <para>If Ptg doesn't need to be changed, returns <code>null</code>
        /// </para></returns>
        private Ptg AdjustPtgDueToColumnCopy(Ptg ptg)
        {
            if (ptg is RefPtg refPtg)
            {
                return ColumnCopyRefPtg(refPtg);
            }

            if (ptg is Ref3DPtg rptg)
            {
                return ColumnCopyRefPtg(rptg);
            }

            if (ptg is Ref3DPxg rpxg)
            {
                return ColumnCopyRefPtg(rpxg);
            }

            if (ptg is Area2DPtgBase areaPtgBase)
            {
                return ColumnCopyAreaPtg(areaPtgBase);
            }

            if (ptg is Area3DPtg aptg)
            {
                return ColumnCopyAreaPtg(aptg);
            }

            if (ptg is Area3DPxg apxg)
            {
                return ColumnCopyAreaPtg(apxg);
            }

            return null;
        }

        private Ref3DPtg AdjustPtgDueToSheetMove(Ptg ptg)
        {
            if (ptg is Ref3DPtg refPtg)
            {
                int oldSheetIndex = refPtg.ExternSheetIndex;

                // we have to handle a few cases here

                // 1. sheet is outside moved sheets, no change necessary
                if (oldSheetIndex < _srcSheetIndex &&
                        oldSheetIndex < _dstSheetIndex)
                {
                    return null;
                }

                if (oldSheetIndex > _srcSheetIndex &&
                        oldSheetIndex > _dstSheetIndex)
                {
                    return null;
                }

                // 2. ptg refers to the moved sheet
                if (oldSheetIndex == _srcSheetIndex)
                {
                    refPtg.ExternSheetIndex = _dstSheetIndex;
                    return refPtg;
                }

                // 3. new index is lower than old one => sheets get moved up
                if (_dstSheetIndex < _srcSheetIndex)
                {
                    refPtg.ExternSheetIndex = oldSheetIndex + 1;
                    return refPtg;
                }

                // 4. new index is higher than old one => sheets get moved down
                if (_dstSheetIndex > _srcSheetIndex)
                {
                    refPtg.ExternSheetIndex = oldSheetIndex - 1;
                    return refPtg;
                }
            }

            return null;
        }

        private Ptg RowMoveRefPtg(RefPtgBase rptg)
        {
            int refRow = rptg.Row;
            if (_firstMovedIndex <= refRow && refRow <= _lastMovedIndex)
            {
                // Rows being moved completely enclose the ref. - move the area
                // ref along with the rows regardless of destination
                rptg.Row = refRow + _amountToMove;
                return rptg;
            }
            // else rules for adjusting area may also depend on the destination
            // of the moved rows

            int destFirstRowIndex = _firstMovedIndex + _amountToMove;
            int destLastRowIndex = _lastMovedIndex + _amountToMove;

            // ref is outside source rows
            // check for clashes with destination

            if (destLastRowIndex < refRow || refRow < destFirstRowIndex)
            {
                // destination rows are completely outside ref
                return null;
            }

            if (destFirstRowIndex <= refRow && refRow <= destLastRowIndex)
            {
                // destination rows enclose the area (possibly exactly)
                return CreateDeletedRef(rptg);
            }

            throw new InvalidOperationException(
                "Situation not covered: (" + _firstMovedIndex + ", " +
                        _lastMovedIndex + ", " + _amountToMove + ", " + 
                        refRow + ", " + refRow + ")");
        }

        private Ptg ColumnMoveRefPtg(RefPtgBase rptg)
        {
            int refColumn = rptg.Column;
            if (_firstMovedIndex <= refColumn && refColumn <= _lastMovedIndex)
            {
                // Columns being moved completely enclose the ref. - move the area
                // ref along with the columns regardless of destination
                rptg.Column = refColumn + _amountToMove;
                return rptg;
            }
            // else rules for adjusting area may also depend on the destination
            // of the moved columns

            int destFirstColumnIndex = _firstMovedIndex + _amountToMove;
            int destLastColumnIndex = _lastMovedIndex + _amountToMove;

            // ref is outside source columns
            // check for clashes with destination

            if (destLastColumnIndex < refColumn || refColumn < destFirstColumnIndex)
            {
                // destination columns are completely outside ref
                return null;
            }

            if (destFirstColumnIndex <= refColumn && refColumn <= destLastColumnIndex)
            {
                // destination columns enclose the area (possibly exactly)
                return CreateDeletedRef(rptg);
            }

            throw new InvalidOperationException(
                "Situation not covered: (" + _firstMovedIndex + ", " +
                        _lastMovedIndex + ", " + _amountToMove + ", " +
                        refColumn + ", " + refColumn + ")");
        }

        private Ptg RowMoveAreaPtg(AreaPtgBase aptg)
        {
            int aFirstRow = aptg.FirstRow;
            int aLastRow = aptg.LastRow;
            if (_firstMovedIndex <= aFirstRow && aLastRow <= _lastMovedIndex)
            {
                // Rows being moved completely enclose the area ref. - move the
                // area ref along with the rows regardless of destination
                aptg.FirstRow = aFirstRow + _amountToMove;
                aptg.LastRow = aLastRow + _amountToMove;
                return aptg;
            }
            // else rules for adjusting area may also depend on the destination
            // of the moved rows

            int destFirstRowIndex = _firstMovedIndex + _amountToMove;
            int destLastRowIndex = _lastMovedIndex + _amountToMove;

            if (aFirstRow < _firstMovedIndex && _lastMovedIndex < aLastRow)
            {
                // Rows moved were originally *completely* within the area ref

                // If the destination of the rows overlaps either the top
                // or bottom of the area ref there will be a change
                if (destFirstRowIndex < aFirstRow 
                    && aFirstRow <= destLastRowIndex)
                {
                    // truncate the top of the area by the moved rows
                    aptg.FirstRow = destLastRowIndex + 1;
                    return aptg;
                }
                else if (destFirstRowIndex <= aLastRow 
                    && aLastRow < destLastRowIndex)
                {
                    // truncate the bottom of the area by the moved rows
                    aptg.LastRow = destFirstRowIndex - 1;
                    return aptg;
                }
                // else - rows have moved completely outside the area ref,
                // or still remain completely within the area ref
                return null; // - no change to the area
            }

            if (_firstMovedIndex <= aFirstRow && aFirstRow <= _lastMovedIndex)
            {
                // Rows moved include the first row of the area ref, but not
                // the last row btw: (aLastRow > _lastMovedIndex)
                if (_amountToMove < 0)
                {
                    // simple case - expand area by shifting top upward
                    aptg.FirstRow = aFirstRow + _amountToMove;
                    return aptg;
                }

                if (destFirstRowIndex > aLastRow)
                {
                    // in this case, excel ignores the row move
                    return null;
                }

                int newFirstRowIx = aFirstRow + _amountToMove;
                if (destLastRowIndex < aLastRow)
                {
                    // end of area is preserved (will remain exact same row)
                    // the top area row is moved simply
                    aptg.FirstRow = newFirstRowIx;
                    return aptg;
                }
                // else - bottom area row has been replaced - both area top and
                // bottom may move now
                int areaRemainingTopRowIx = _lastMovedIndex + 1;
                if (destFirstRowIndex > areaRemainingTopRowIx)
                {
                    // old top row of area has moved deep within the area, and
                    // exposed a new top row
                    newFirstRowIx = areaRemainingTopRowIx;
                }

                aptg.FirstRow = newFirstRowIx;
                aptg.LastRow = Math.Max(aLastRow, destLastRowIndex);
                return aptg;
            }

            if (_firstMovedIndex <= aLastRow && aLastRow <= _lastMovedIndex)
            {
                // Rows moved include the last row of the area ref, but not the
                // first. btw: (aFirstRow < _firstMovedIndex)
                if (_amountToMove > 0)
                {
                    // simple case - expand area by shifting bottom downward
                    aptg.LastRow = aLastRow + _amountToMove;
                    return aptg;
                }

                if (destLastRowIndex < aFirstRow)
                {
                    // in this case, excel ignores the row move
                    return null;
                }

                int newLastRowIx = aLastRow + _amountToMove;
                if (destFirstRowIndex > aFirstRow)
                {
                    // top of area is preserved (will remain exact same row)
                    // the bottom area row is moved simply
                    aptg.LastRow = newLastRowIx;
                    return aptg;
                }
                // else - top area row has been replaced - both area top and
                // bottom may move now
                int areaRemainingBottomRowIx = _firstMovedIndex - 1;
                if (destLastRowIndex < areaRemainingBottomRowIx)
                {
                    // old bottom row of area has moved up deep within the
                    // area, and exposed a new bottom row
                    newLastRowIx = areaRemainingBottomRowIx;
                }

                aptg.FirstRow = Math.Min(aFirstRow, destFirstRowIndex);
                aptg.LastRow = newLastRowIx;
                return aptg;
            }
            // else source rows include none of the rows of the area ref
            // check for clashes with destination

            if (destLastRowIndex < aFirstRow || aLastRow < destFirstRowIndex)
            {
                // destination rows are completely outside area ref
                return null;
            }

            if (destFirstRowIndex <= aFirstRow && aLastRow <= destLastRowIndex)
            {
                // destination rows enclose the area (possibly exactly)
                return CreateDeletedRef(aptg);
            }

            if (aFirstRow <= destFirstRowIndex && destLastRowIndex <= aLastRow)
            {
                // destination rows are within area ref (possibly exact on top
                // or bottom, but not both)
                return null; // - no change to area
            }

            if (destFirstRowIndex < aFirstRow && aFirstRow <= destLastRowIndex)
            {
                // dest rows overlap top of area
                // - truncate the top
                aptg.FirstRow = destLastRowIndex + 1;
                return aptg;
            }

            if (destFirstRowIndex <= aLastRow && aLastRow < destLastRowIndex)
            {
                // dest rows overlap bottom of area
                // - truncate the bottom
                aptg.LastRow = destFirstRowIndex - 1;
                return aptg;
            }

            throw new InvalidOperationException(
                "Situation not covered: (" + _firstMovedIndex + ", " +
                        _lastMovedIndex + ", " + _amountToMove + ", " + 
                        aFirstRow + ", " + aLastRow + ")");
        }

        private Ptg ColumnMoveAreaPtg(AreaPtgBase aptg)
        {
            int aFirstColumn = aptg.FirstColumn;
            int aLastColumn = aptg.LastColumn;
            if (_firstMovedIndex <= aFirstColumn && aLastColumn <= _lastMovedIndex)
            {
                // Columns being moved completely enclose the area ref. - move the
                // area ref along with the columns regardless of destination
                aptg.FirstColumn = aFirstColumn + _amountToMove;
                aptg.LastColumn = aLastColumn + _amountToMove;
                return aptg;
            }
            // else rules for adjusting area may also depend on the destination
            // of the moved columns

            int destFirstColumnIndex = _firstMovedIndex + _amountToMove;
            int destLastColumnIndex = _lastMovedIndex + _amountToMove;

            if (aFirstColumn < _firstMovedIndex && _lastMovedIndex < aLastColumn)
            {
                // Columns moved were originally *completely* within the area ref

                // If the destination of the columns overlaps either the left
                // or right of the area ref there will be a change
                if (destFirstColumnIndex < aFirstColumn
                    && aFirstColumn <= destLastColumnIndex)
                {
                    // truncate the left of the area by the moved columns
                    aptg.FirstColumn = destLastColumnIndex + 1;
                    return aptg;
                }
                else if (destFirstColumnIndex <= aLastColumn
                    && aLastColumn < destLastColumnIndex)
                {
                    // truncate the right of the area by the moved columns
                    aptg.LastColumn = destFirstColumnIndex - 1;
                    return aptg;
                }
                // else - columns have moved completely outside the area ref,
                // or still remain completely within the area ref
                return null; // - no change to the area
            }

            if (_firstMovedIndex <= aFirstColumn && aFirstColumn <= _lastMovedIndex)
            {
                // Columns moved include the first column of the area ref, but not
                // the last column btw: (aLastColumn > _lastMovedIndex)
                if (_amountToMove < 0)
                {
                    // simple case - expand area by shifting left to the left
                    aptg.FirstColumn = aFirstColumn + _amountToMove;
                    return aptg;
                }

                if (destFirstColumnIndex > aLastColumn)
                {
                    // in this case, excel ignores the column move
                    return null;
                }

                int newFirstColumnIx = aFirstColumn + _amountToMove;
                if (destLastColumnIndex < aLastColumn)
                {
                    // end of area is preserved (will remain exact same column)
                    // the left area column is moved simply
                    aptg.FirstColumn = newFirstColumnIx;
                    return aptg;
                }
                // else - right area column has been replaced - both area left and
                // right may move now
                int areaRemainingLeftColumnIx = _lastMovedIndex + 1;
                if (destFirstColumnIndex > areaRemainingLeftColumnIx)
                {
                    // old left column of area has moved deep within the area, and
                    // exposed a new left column
                    newFirstColumnIx = areaRemainingLeftColumnIx;
                }

                aptg.FirstColumn = newFirstColumnIx;
                aptg.LastColumn = Math.Max(aLastColumn, destLastColumnIndex);
                return aptg;
            }

            if (_firstMovedIndex <= aLastColumn && aLastColumn <= _lastMovedIndex)
            {
                // Columns moved include the last column of the area ref, but not the
                // first. btw: (aFirstColumn < _firstMovedIndex)
                if (_amountToMove > 0)
                {
                    // simple case - expand area by shifting right to the right
                    aptg.LastColumn = aLastColumn + _amountToMove;
                    return aptg;
                }

                if (destLastColumnIndex < aFirstColumn)
                {
                    // in this case, excel ignores the column move
                    return null;
                }

                int newLastColumnIx = aLastColumn + _amountToMove;
                if (destFirstColumnIndex > aFirstColumn)
                {
                    // left of area is preserved (will remain exact same column)
                    // the right area column is moved simply
                    aptg.LastColumn = newLastColumnIx;
                    return aptg;
                }
                // else - left area column has been replaced - both area left and
                // right may move now
                int areaRemainingRightColumnIx = _firstMovedIndex - 1;
                if (destLastColumnIndex < areaRemainingRightColumnIx)
                {
                    // old right column of area has moved left deep within the
                    // area, and exposed a new right column
                    newLastColumnIx = areaRemainingRightColumnIx;
                }

                aptg.FirstColumn = Math.Min(aFirstColumn, destFirstColumnIndex);
                aptg.LastColumn = newLastColumnIx;
                return aptg;
            }
            // else source columns include none of the columns of the area ref
            // check for clashes with destination

            if (destLastColumnIndex < aFirstColumn || aLastColumn < destFirstColumnIndex)
            {
                // destination columns are completely outside area ref
                return null;
            }

            if (destFirstColumnIndex <= aFirstColumn && aLastColumn <= destLastColumnIndex)
            {
                // destination columns enclose the area (possibly exactly)
                return CreateDeletedRef(aptg);
            }

            if (aFirstColumn <= destFirstColumnIndex && destLastColumnIndex <= aLastColumn)
            {
                // destination columns are within area ref (possibly exact on left
                // or right, but not both)
                return null; // - no change to area
            }

            if (destFirstColumnIndex < aFirstColumn && aFirstColumn <= destLastColumnIndex)
            {
                // dest columns overlap left of area
                // - truncate the left
                aptg.FirstColumn = destLastColumnIndex + 1;
                return aptg;
            }

            if (destFirstColumnIndex <= aLastColumn && aLastColumn < destLastColumnIndex)
            {
                // dest columns overlap right of area
                // - truncate the right
                aptg.LastColumn = destFirstColumnIndex - 1;
                return aptg;
            }

            throw new InvalidOperationException(
                "Situation not covered: (" + _firstMovedIndex + ", " +
                        _lastMovedIndex + ", " + _amountToMove + ", " +
                        aFirstColumn + ", " + aLastColumn + ")");
        }

        /// <summary>
        /// Modifies rptg in-place and return a reference to rptg if the cell 
        /// reference would move due to a row copy operation
        /// </summary>
        /// <param name="rptg"></param>
        /// <returns><code>null</code> or {@link #RefErrorPtg} if no change was
        /// made</returns>
        private Ptg RowCopyRefPtg(RefPtgBase rptg)
        {
            int refRow = rptg.Row;
            if (rptg.IsRowRelative)
            {
                // check new location where the ref is located
                int destRowIndex = _firstMovedIndex + _amountToMove;
                if (destRowIndex < 0 || _version.LastRowIndex < destRowIndex)
                {
                    return CreateDeletedRef(rptg);
                }
                // check new location where the ref points to
                int newRowIndex = refRow + _amountToMove;
                if(newRowIndex < 0 || _version.LastRowIndex < newRowIndex)
                {
                    return CreateDeletedRef(rptg);
                }
                rptg.Row = newRowIndex;
                return rptg;
            }

            return null;
        }

        /// <summary>
        /// Modifies rptg in-place and return a reference to rptg if the cell 
        /// reference would move due to a column copy operation
        /// </summary>
        /// <param name="rptg"></param>
        /// <returns><code>null</code> or {@link #RefErrorPtg} if no change was
        /// made</returns>
        private Ptg ColumnCopyRefPtg(RefPtgBase rptg)
        {
            int refColumn = rptg.Column;
            if (rptg.IsColRelative)
            {
                int destColumnIndex = _firstMovedIndex + _amountToMove;
                if (destColumnIndex < 0 || _version.LastColumnIndex < destColumnIndex)
                {
                    return CreateDeletedRef(rptg);
                }

                rptg.Column = refColumn + _amountToMove;
                return rptg;
            }

            return null;
        }

        /// <summary>
        /// Modifies aptg in-place and return a reference to aptg if the first 
        /// or last row of of the Area reference would move due to a row 
        /// copy operation
        /// </summary>
        /// <param name="aptg"></param>
        /// <returns><code>null</code> or <see cref="AreaErrPtg"/>if no change 
        /// was made</returns>
        private Ptg RowCopyAreaPtg(AreaPtgBase aptg)
        {
            bool changed = false;

            int aFirstRow = aptg.FirstRow;
            int aLastRow = aptg.LastRow;

            if (aptg.IsFirstRowRelative)
            {
                int destFirstRowIndex = aFirstRow + _amountToMove;
                if (destFirstRowIndex < 0 
                    || _version.LastRowIndex < destFirstRowIndex)
                {
                    return CreateDeletedRef(aptg);
                }

                aptg.FirstRow = destFirstRowIndex;
                changed = true;
            }

            if (aptg.IsLastRowRelative)
            {
                int destLastRowIndex = aLastRow + _amountToMove;
                if (destLastRowIndex < 0 
                    || _version.LastRowIndex < destLastRowIndex)
                {
                    return CreateDeletedRef(aptg);
                }

                aptg.LastRow = destLastRowIndex;
                changed = true;
            }

            if (changed)
            {
                aptg.SortTopLeftToBottomRight();
            }

            return changed ? aptg : null;
        }

        /// <summary>
        /// Modifies aptg in-place and return a reference to aptg if the first 
        /// or last column of of the Area reference would move due to a column 
        /// copy operation
        /// </summary>
        /// <param name="aptg"></param>
        /// <returns><code>null</code> or <see cref="AreaErrPtg"/>if no change 
        /// was made</returns>
        private Ptg ColumnCopyAreaPtg(AreaPtgBase aptg)
        {
            bool changed = false;

            int aFirstColumn = aptg.FirstColumn;
            int aLastColumn = aptg.LastColumn;

            if (aptg.IsFirstColRelative)
            {
                int destFirstColumnIndex = aFirstColumn + _amountToMove;
                if (destFirstColumnIndex < 0
                    || _version.LastColumnIndex < destFirstColumnIndex)
                {
                    return CreateDeletedRef(aptg);
                }

                aptg.FirstColumn = destFirstColumnIndex;
                changed = true;
            }

            if (aptg.IsLastColRelative)
            {
                int destLastColumnIndex = aLastColumn + _amountToMove;
                if (destLastColumnIndex < 0
                    || _version.LastColumnIndex < destLastColumnIndex)
                {
                    return CreateDeletedRef(aptg);
                }

                aptg.LastColumn = destLastColumnIndex;
                changed = true;
            }

            if (changed)
            {
                aptg.SortTopLeftToBottomRight();
            }

            return changed ? aptg : null;
        }

        private static Ptg CreateDeletedRef(Ptg ptg)
        {
            if (ptg is RefPtg)
            {
                return new RefErrorPtg();
            }

            if (ptg is Ref3DPtg rptg)
            {
                return new DeletedRef3DPtg(rptg.ExternSheetIndex);
            }

            if (ptg is AreaPtg)
            {
                return new AreaErrPtg();
            }

            if (ptg is Area3DPtg area3DPtg)
            {
                return new DeletedArea3DPtg(area3DPtg.ExternSheetIndex);
            }

            if (ptg is Ref3DPxg pxg)
            {
                return 
                    new Deleted3DPxg(pxg.ExternalWorkbookNumber, pxg.SheetName);
            }

            if (ptg is Area3DPxg areaPxg)
            {
                return new Deleted3DPxg(
                    areaPxg.ExternalWorkbookNumber, 
                    areaPxg.SheetName);
            }

            throw new ArgumentException(
                "Unexpected ref ptg class (" + ptg.GetType().Name + ")");
        }
    }
}
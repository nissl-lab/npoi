/*
* Licensed to the Apache Software Foundation (ASF) Under one or more
* contributor license agreements.  See the NOTICE file distributed with
* this work for Additional information regarding copyright ownership.
* The ASF licenses this file to You Under the Apache License, Version 2.0
* (the "License"); you may not use this file except in compliance with
* the License.  You may obtain a copy of the License at
*
*     http://www.apache.org/licenses/LICENSE-2.0
*
* Unless required by applicable law or agreed to in writing, software
* distributed Under the License is distributed on an "AS Is" BASIS,
* WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
* See the License for the specific language governing permissions and
* limitations Under the License.
*/


namespace NPOI.SS.Formula.Functions
{
    using System;
    using NPOI.SS.Formula.Eval;
    using System.Text;

    /**
     * Implementation for Excel function OFFSet()<p/>
     * 
     * OFFSet returns an area reference that Is a specified number of rows and columns from a 
     * reference cell or area.<p/>
     * 
     * <b>Syntax</b>:<br/>
     * <b>OFFSet</b>(<b>reference</b>, <b>rows</b>, <b>cols</b>, height, width)<p/>
     * <b>reference</b> Is the base reference.<br/>
     * <b>rows</b> Is the number of rows up or down from the base reference.<br/>
     * <b>cols</b> Is the number of columns left or right from the base reference.<br/>
     * <b>height</b> (default same height as base reference) Is the row Count for the returned area reference.<br/>
     * <b>width</b> (default same width as base reference) Is the column Count for the returned area reference.<br/>
     * 
     * @author Josh Micich
     */
    public class Offset : Function, FreeRefFunction
    {
        // These values are specific to BIFF8
        //private const int LAST_VALID_ROW_INDEX = 0xFFFF;
        //private const int LAST_VALID_COLUMN_INDEX = 0xFF;


        /**
         * Exceptions are used within this class to help simplify flow control when error conditions
         * are enCountered 
         */
        [Serializable]
        private sealed class EvalEx : Exception
        {
            private ErrorEval _error;

            public EvalEx(ErrorEval error)
            {
                _error = error;
            }
            public ErrorEval GetError()
            {
                return _error;
            }
        }

        /** 
         * A one dimensional base + offset.  Represents either a row range or a column range.
         * Two instances of this class toGether specify an area range.
         */
        /* package */
        public class LinearOffsetRange
        {

            // held as longs so that an offset or a length near the limits of an int cannot wrap around
            private readonly long _offset;
            private readonly long _Length;

            public LinearOffsetRange(int offset, int length)
                : this((long)offset, (long)length)
            {
            }

            private LinearOffsetRange(long offset, long length)
            {
                if (length == 0)
                {
                    // handled that condition much earlier
                    throw new ArgumentException("Length may not be zero");
                }
                _offset = offset;
                _Length = length;
            }

            public long FirstIndex
            {
                get
                {
                    return _offset;
                }
            }
            /**
             * @return the index of the last row or column, which is only the far end of the range
             * once the range has been {@link NormaliseAndTranslate(int) normalised}
             */
            public long LastIndex
            {
                get
                {
                    return (_offset + _Length - 1);
                }
            }
            /**
             * Moves the range by the specified translation amount.<p/>
             * 
             * This method also 'normalises' the range: Excel specifies that the width and height 
             * parameters (Length field here) cannot be negative.  However, OFFSet() does produce
             * sensible results in these cases.  That behavior Is replicated here. <p/>
             * 
             * @param translationAmount may be zero negative or positive
             * 
             * @return the equivalent <c>LinearOffsetRange</c> with a positive Length, moved by the
             * specified translationAmount.
             */
            public LinearOffsetRange NormaliseAndTranslate(int translationAmount)
            {
                if (_Length > 0)
                {
                    if (translationAmount == 0)
                    {
                        return this;
                    }
                    return new LinearOffsetRange(translationAmount + _offset, _Length);
                }
                return new LinearOffsetRange(translationAmount + _offset + _Length + 1, -_Length);
            }

            public bool IsOutOfBounds(int lowValidIx, int highValidIx)
            {
                if (_offset < lowValidIx)
                {
                    return true;
                }
                if (LastIndex > highValidIx)
                {
                    return true;
                }
                return false;
            }
            public override String ToString()
            {
                StringBuilder sb = new StringBuilder(64);
                sb.Append(GetType().Name).Append(" [");
                sb.Append(_offset).Append("...").Append(LastIndex);
                sb.Append("]");
                return sb.ToString();
            }
        }


        /**
         * Encapsulates either an area or cell reference which may be 2d or 3d.
         */
        private sealed class BaseRef
        {
            private const int INVALID_SHEET_INDEX = -1;
            private readonly int _firstRowIndex;
            private readonly int _firstColumnIndex;
            private readonly int _width;
            private readonly int _height;
            private readonly RefEval _refEval;
		    private readonly AreaEval _areaEval;

            public BaseRef(RefEval re)
            {
                _refEval = re;
                _areaEval = null;
                _firstRowIndex = re.Row;
                _firstColumnIndex = re.Column;
                _height = 1;
                _width = 1;
            }

            public BaseRef(AreaEval ae)
            {
                _refEval = null;
                _areaEval = ae;
                _firstRowIndex = ae.FirstRow;
                _firstColumnIndex = ae.FirstColumn;
                _height = ae.LastRow - ae.FirstRow + 1;
                _width = ae.LastColumn - ae.FirstColumn + 1;
            }

            public int Width
            {
                get
                {
                    return _width;
                }
            }

            public int Height
            {
                get
                {
                    return _height;
                }
            }

            public int FirstRowIndex
            {
                get
                {
                    return _firstRowIndex;
                }
            }

            public int FirstColumnIndex
            {
                get
                {
                    return _firstColumnIndex;
                }
            }
            public AreaEval Offset(int relFirstRowIx, int relLastRowIx,int relFirstColIx, int relLastColIx)
            {
                if (_refEval == null)
                {
                    return _areaEval.Offset(relFirstRowIx, relLastRowIx, relFirstColIx, relLastColIx);
                }
                return _refEval.Offset(relFirstRowIx, relLastRowIx, relFirstColIx, relLastColIx);
            }
        }

        /**
        * Evaluates OFFSET without knowing the workbook, so the result is only checked against the
        * limits of {@link SpreadsheetVersion#EXCEL2007}, the largest sheet. Prefer
        * {@link #evaluate(ValueEval[], OperationEvaluationContext)}, which uses the limits of the
        * workbook that is being evaluated.
        */
        public ValueEval Evaluate(ValueEval[] args, int srcCellRow, int srcCellCol)
        {
            return Evaluate(args, srcCellRow, srcCellCol, SpreadsheetVersion.EXCEL2007);
        }

        /**
         * Evaluates OFFSET, answering {@code #REF!} when the result is not within a sheet of the
         * workbook that is being evaluated: a reference past column {@code IV} or row {@code 65536}
         * is an error in a {@code .xls} workbook.                  
         */
        public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
        {
            return Evaluate(args, ec.RowIndex, ec.ColumnIndex, ec.GetWorkbook().GetSpreadsheetVersion());
        }

        private static ValueEval Evaluate(ValueEval[] args, int srcCellRow, int srcCellCol,
            SpreadsheetVersion ssVersion)
        {
            if(args.Length < 3 || args.Length > 5)
            {
                return ErrorEval.VALUE_INVALID;
            }

            try
            {
                BaseRef baseRef = EvaluateBaseRef(args[0]);
                // optional arguments
                // If offsets are omitted, it is assumed to be 0.
                int rowOffset = (args[1] is MissingArgEval) ? 0 : EvaluateIntArg(args[1], srcCellRow, srcCellCol);
                int columnOffset = (args[2] is MissingArgEval) ? 0 : EvaluateIntArg(args[2], srcCellRow, srcCellCol);
                int height = baseRef.Height;
                int width = baseRef.Width;
                // optional arguments
                // If height or width are omitted, it is assumed to be the same height or width as reference.
                switch (args.Length)
                {
                    case 5:
                        if (args[4] is not MissingArgEval) {
                            width = EvaluateIntArg(args[4], srcCellRow, srcCellCol);
                        }
                        // fall-through to pick up height 
                        if (args[3] is not MissingArgEval)
                        {
                            height = EvaluateIntArg(args[3], srcCellRow, srcCellCol);
                        }
                        break;
                    case 4:
                        if (args[3] is not MissingArgEval) {
                            height = EvaluateIntArg(args[3], srcCellRow, srcCellCol);
                        }
                        break;
                    default:
                        break;
                }
                // Zero height or width raises #REF! error
                if (height == 0 || width == 0)
                {
                    return ErrorEval.REF_INVALID;
                }
                LinearOffsetRange rowOffsetRange = new LinearOffsetRange(rowOffset, height);
                LinearOffsetRange colOffsetRange = new LinearOffsetRange(columnOffset, width);
                return CreateOffset(baseRef, rowOffsetRange, colOffsetRange, ssVersion);
            }
            catch (EvaluationException e)
            {
                return e.GetErrorEval();
            }
        }


        private static AreaEval CreateOffset(BaseRef baseRef,
            LinearOffsetRange orRow, LinearOffsetRange orCol, SpreadsheetVersion ssVersion)
        {

            LinearOffsetRange absRows = orRow.NormaliseAndTranslate(baseRef.FirstRowIndex);
            LinearOffsetRange absCols = orCol.NormaliseAndTranslate(baseRef.FirstColumnIndex);

            if (absRows.IsOutOfBounds(0, ssVersion.LastRowIndex))
            {
                throw new EvaluationException(ErrorEval.REF_INVALID);
            }
            if (absCols.IsOutOfBounds(0, ssVersion.LastColumnIndex))
            {
                throw new EvaluationException(ErrorEval.REF_INVALID);
            }
            // the normalised ranges are within the sheet, so they fit an int, and they have the first index
            // before the last one also when the height or the width is negative
            int baseRow = baseRef.FirstRowIndex;
            int baseCol = baseRef.FirstColumnIndex;
            return baseRef.Offset(
                (int)absRows.FirstIndex - baseRow, (int)absRows.LastIndex - baseRow,
                (int)absCols.FirstIndex - baseCol, (int)absCols.LastIndex - baseCol);
        }


        private static BaseRef EvaluateBaseRef(ValueEval eval)
        {

            if (eval is RefEval refEval)
            {
                return new BaseRef(refEval);
            }
            if (eval is AreaEval areaEval)
            {
                return new BaseRef(areaEval);
            }
            if (eval is ErrorEval errorEval)
            {
                throw new EvaluationException(errorEval);
            }
            throw new EvaluationException(ErrorEval.VALUE_INVALID);
        }


        /**
         * OFFSet's numeric arguments (2..5) have similar Processing rules
         */
        public static int EvaluateIntArg(ValueEval eval, int srcCellRow, int srcCellCol)
        {
            ValueEval ve = OperandResolver.GetSingleValue(eval, srcCellRow, srcCellCol);
            return OperandResolver.CoerceValueToInt(ve);
        }

        /**
         * Fractional values are silently truncated by Excel.
         * Truncation Is toward negative infinity.
         */
        /* package */
        public static int ConvertDoubleToInt(double d)
        {
            // Note - the standard java type conversion from double to int truncates toward zero.
            // but Math.floor() truncates toward negative infinity
            return (int)Math.Floor(d);
        }


        private static double EvaluateDoubleArg(ValueEval eval, int srcCellRow, int srcCellCol)
        {
            ValueEval ve = OperandResolver.GetSingleValue(eval, srcCellRow, srcCellCol);

            if (ve is NumericValueEval valueEval)
            {
                return valueEval.NumberValue;
            }
            if (ve is StringEval se)
            {
                double d = OperandResolver.ParseDouble(se.StringValue);
                if (double.IsNaN(d))
                {
                    throw new EvalEx(ErrorEval.VALUE_INVALID);
                }
                return d;
            }
            if (ve is BoolEval boolEval)
            {
                // in the context of OFFSet, bools resolve to 0 and 1.
                if (boolEval.BooleanValue)
                {
                    return 1;
                }
                return 0;
            }
            throw new Exception("Unexpected eval type (" + ve.GetType().Name + ")");
        }
    }
}
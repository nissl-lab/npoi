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

namespace NPOI.SS.Formula.Functions
{
    using System;
    using NPOI.SS.Formula;
    using NPOI.SS.Formula.Eval;
    using NPOI.SS.UserModel;

    /**
     * Implementation for the Excel EOMONTH() function.<p/>
     * <p/>
     * EOMONTH() returns the date of the last day of a month..<p/>
     * <p/>
     * <b>Syntax</b>:<br/>
     * <b>EOMONTH</b>(<b>start_date</b>,<b>months</b>)<p/>
     * <p/>
     * <b>start_date</b> is the starting date of the calculation
     * <b>months</b> is the number of months to be Added to <b>start_date</b>,
     * to give a new date. For this new date, <b>EOMONTH</b> returns the date of
     * the last day of the month. <b>months</b> may be positive (in the future),
     * zero or negative (in the past).
     */
    public class EOMonth : FreeRefFunction
    {

        public static FreeRefFunction instance = new EOMonth();


        // 9999-12-31
        private const int MaxDateSerial = 2958465;
        private static readonly DateTime DayZero = new DateTime(1899, 12, 31);
        private static readonly DateTime FirstDayAfterLeapBug = new DateTime(1900, 3, 1);

        public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
        {
            if (args.Length != 2)
            {
                return ErrorEval.VALUE_INVALID;
            }

            try
            {
                double startDateAsNumber = GetValue(args[0], ec);
                if (startDateAsNumber < 0 || startDateAsNumber >= MaxDateSerial + 1)
                {
                    return ErrorEval.NUM_ERROR;
                }
                double months = Math.Truncate(GetValue(args[1], ec));
                if (Math.Abs(months) > 12 * 10000)
                {
                    return ErrorEval.NUM_ERROR;
                }

                return EndOfMonth((int)startDateAsNumber, (int)months);
            }
            catch (EvaluationException e)
            {
                return e.GetErrorEval();
            }
        }

        // Excel drops the time of day and reads its serial numbers with the 1900 calendar:
        // 0 is January 0, 1900 and 60 is February 29, 1900. The end of February 1900 is still 59.
        private static ValueEval EndOfMonth(int startSerial, int months)
        {
            int year;
            int month;
            if (startSerial == 0 || startSerial == 60)
            {
                year = 1900;
                month = startSerial == 0 ? 1 : 2;
            }
            else
            {
                DateTime startDate = DayZero.AddDays(startSerial < 60 ? startSerial : startSerial - 1);
                year = startDate.Year;
                month = startDate.Month;
            }

            int totalMonths = year * 12 + month - 1 + months;
            int resultYear = totalMonths / 12;
            int resultMonth = totalMonths % 12 + 1;
            if (totalMonths < 1900 * 12 || resultYear > 9999)
            {
                return ErrorEval.NUM_ERROR;
            }

            DateTime lastDay = new DateTime(resultYear, resultMonth, DateTime.DaysInMonth(resultYear, resultMonth));
            return new NumberEval((lastDay - DayZero).Days + (lastDay >= FirstDayAfterLeapBug ? 1 : 0));
        }

        // Excel takes numbers and text that reads as a number, but not TRUE or FALSE.
        private static double GetValue(ValueEval arg, OperationEvaluationContext ec)
        {
            ValueEval value = OperandResolver.GetSingleValue(arg, ec.RowIndex, ec.ColumnIndex);
            if (value is BoolEval)
            {
                throw new EvaluationException(ErrorEval.VALUE_INVALID);
            }
            return NumericFunction.SingleOperandEvaluate(value, ec.RowIndex, ec.ColumnIndex);
        }
    }

}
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

namespace NPOI.SS.Formula.Functions
{
    using NPOI.SS.Formula.Eval;
    using System;
    using NPOI.SS.UserModel;


    /**
     * Implementation of Excel 'Analysis ToolPak' function EDATE()<br/>
     *
     * Adds a specified number of months to the specified date.<p/>
     *
     * <b>Syntax</b><br/>
     * <b>EDATE</b>(<b>date</b>, <b>number</b>)
     *
     * <p/>
     *
     * @author Tomas Herceg
     */
    public class EDate : FreeRefFunction
    {

        public static FreeRefFunction Instance = new EDate();

        internal EDate()
        {
            // enforce singleton
        }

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
                double startDateAsNumber = GetValue(args[0]);
                if (double.IsNaN(startDateAsNumber) || startDateAsNumber < 0 || startDateAsNumber >= MaxDateSerial + 1)
                {
                    return ErrorEval.NUM_ERROR;
                }
                double offsetInMonthAsNumber = Math.Truncate(GetValue(args[1]));
                if (double.IsNaN(offsetInMonthAsNumber) || Math.Abs(offsetInMonthAsNumber) > 12 * 10000)
                {
                    return ErrorEval.NUM_ERROR;
                }

                return AddMonths((int)startDateAsNumber, (int)offsetInMonthAsNumber);
            }
            catch (EvaluationException e)
            {
                return e.GetErrorEval();
            }
        }

        // Excel drops the time of day and reads its serial numbers with the 1900 calendar:
        // 0 is January 0, 1900 and 60 is February 29, 1900.
        private static ValueEval AddMonths(int startSerial, int months)
        {
            int year;
            int month;
            int day;
            if (startSerial == 0)
            {
                year = 1900;
                month = 1;
                day = 0;
            }
            else if (startSerial == 60)
            {
                year = 1900;
                month = 2;
                day = 29;
            }
            else
            {
                DateTime startDate = DayZero.AddDays(startSerial < 60 ? startSerial : startSerial - 1);
                year = startDate.Year;
                month = startDate.Month;
                day = startDate.Day;
            }

            int totalMonths = year * 12 + month - 1 + months;
            int resultYear = totalMonths / 12;
            int resultMonth = totalMonths % 12 + 1;
            if (totalMonths < 1900 * 12 || resultYear > 9999)
            {
                return ErrorEval.NUM_ERROR;
            }

            DateTime firstOfMonth = new DateTime(resultYear, resultMonth, 1);
            int resultDay = Math.Min(day, DateTime.DaysInMonth(resultYear, resultMonth));
            int firstSerial = (firstOfMonth - DayZero).Days + (firstOfMonth >= FirstDayAfterLeapBug ? 1 : 0);
            return new NumberEval(firstSerial + resultDay - 1);
        }

        private static double GetValue(ValueEval arg)
        {
            if (arg is NumberEval eval)
            {
                return eval.NumberValue;
            }
            if (arg is BlankEval)
            {
                return 0;
            }
            if (arg is RefEval refEval)
            {
                if (refEval.NumberOfSheets > 1)
                {
                    // Multi-Sheet references are not supported
                    throw new EvaluationException(ErrorEval.VALUE_INVALID);
                }

                ValueEval innerValueEval = refEval.GetInnerValueEval(refEval.FirstSheetIndex);
                if (innerValueEval is NumberEval numberEval)
                {
                    return numberEval.NumberValue;
                }
                if (innerValueEval is BlankEval)
                {
                    return 0;
                }
            }
            throw new EvaluationException(ErrorEval.VALUE_INVALID);
        }
    }
}
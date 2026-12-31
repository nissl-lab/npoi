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
using System.Collections.Generic;
using NPOI.SS.Formula.Eval;
using NPOI.SS.UserModel;
namespace NPOI.SS.Formula.Atp
{
    /**
     * A calculator for workdays, considering dates as excel representations.
     * 
     * @author jfaenomoto@gmail.com
     */
    public class WorkdayCalculator
    {

        public static WorkdayCalculator instance = new WorkdayCalculator();
        private static readonly Dictionary<int, List<int>> weekendTypeMap = new Dictionary<int, List<int>>();
        /**
         * Constructor.
         */
        private WorkdayCalculator()
        {
            // enforcing singleton
        }

        static WorkdayCalculator()
        {
            weekendTypeMap.Add(1, new List<int>() { 7, 1 });
            weekendTypeMap.Add(2, new List<int>() { 1, 2 });
            weekendTypeMap.Add(3, new List<int>() { 2, 3 });
            weekendTypeMap.Add(4, new List<int>() { 3, 4 });
            weekendTypeMap.Add(5, new List<int>() { 4, 5 });
            weekendTypeMap.Add(6, new List<int>() { 5, 6 });
            weekendTypeMap.Add(7, new List<int>() { 6, 7 });
            weekendTypeMap.Add(11, new List<int>() { 1 });
            weekendTypeMap.Add(12, new List<int>() { 2 });
            weekendTypeMap.Add(13, new List<int>() { 3 });
            weekendTypeMap.Add(14, new List<int>() { 4 });
            weekendTypeMap.Add(15, new List<int>() { 5 });
            weekendTypeMap.Add(16, new List<int>() { 6 });
            weekendTypeMap.Add(17, new List<int>() { 7 });
        }

        /**
         * Calculate how many workdays are there between a start and an end date, as excel representations, considering a range of holidays.
         * 
         * @param start start date.
         * @param end end date.
         * @param holidays an array of holidays.
         * @return number of workdays between start and end dates, including both dates.
         */
        public int CalculateWorkdays(double start, double end, double[] holidays)
        {
            int saturdaysPast = this.PastDaysOfWeek(start, end, DayOfWeek.Saturday);
            int sundaysPast = this.PastDaysOfWeek(start, end, DayOfWeek.Sunday);
            int nonWeekendHolidays = this.CalculateNonWeekendHolidays(start, end, holidays);
            // Excel drops the time of day
            return (int)(Math.Floor(end) - Math.Floor(start) + 1) - saturdaysPast - sundaysPast - nonWeekendHolidays;
        }

        /**
         * Calculate the workday past x workdays from a starting date, considering a range of holidays.
         * 
         * @param start start date.
         * @param workdays number of workdays to be past from starting date.
         * @param holidays an array of holidays.
         * @return date past x workdays.
         */
        public DateTime CalculateWorkdays(double start, int workdays, double[] holidays)
        {
            // Excel drops the time of day
            DateTime startDate = DateUtil.GetJavaDate(Math.Floor(start));
            //Calendar endDate = Calendar.getInstance();
            //endDate.setTime(startDate);
            int direction = workdays < 0 ? -1 : 1;
            DateTime endDate = startDate;
            double excelEndDate = DateUtil.GetExcelDate(endDate);
            while (workdays != 0)
            {
                endDate = endDate.AddDays(direction);
                excelEndDate += direction;
                if (endDate.DayOfWeek!= DayOfWeek.Saturday
                        && endDate.DayOfWeek != DayOfWeek.Sunday
                        && !IsHoliday(excelEndDate, holidays))
                {
                    workdays -= direction;
                }
            }
            //DateTime endDate = startDate.AddDays(workdays);
            //int skippedDays = 0;
            //do
            //{
            //    double end = DateUtil.GetExcelDate(endDate);
            //    int saturdaysPast = this.PastDaysOfWeek(start, end, DayOfWeek.Saturday);
            //    int sundaysPast = this.PastDaysOfWeek(start, end, DayOfWeek.Sunday);
            //    int nonWeekendHolidays = this.CalculateNonWeekendHolidays(start, end, holidays);
            //    skippedDays = saturdaysPast + sundaysPast + nonWeekendHolidays;
            //    endDate = endDate.AddDays(skippedDays);
            //    start = end + IsNonWorkday(end, holidays);
            //} while (skippedDays != 0);
            return endDate;
        }
        /**
     * Calculate the workday past x workdays from a starting date, considering a range of holidays.
     *
     * @param start start date.
     * @param workdays number of workdays to be past from starting date.
     * @param weekendType weekend parameter (see https://support.microsoft.com/en-us/office/workday-intl-function-a378391c-9ba7-4678-8a39-39611a9bf81d)
     * @param holidays an array of holidays.
     * @return date past x workdays.
     */
        public DateTime CalculateWorkdays(double start, int workdays, int weekendType, double[] holidays)
        {
            List<int> weekendDays = new List<int>() { 7, 1 };
            if (weekendTypeMap.TryGetValue(weekendType, out List<int> value))
                weekendDays= value;
            return CalculateWorkdays(start, workdays, weekendDays, holidays);
        }

        /**
     * Calculate the workday past x workdays from a starting date, considering a range of holidays.
     *
     * @param start start date.
     * @param workdays number of workdays to be past from starting date.
     * @param weekendDays the weekend days, 1 (Sunday) to 7 (Saturday).
     * @param holidays an array of holidays.
     * @return date past x workdays.
     */
        internal DateTime CalculateWorkdays(double start, int workdays, IList<int> weekendDays, double[] holidays)
        {
            // Excel drops the time of day
            DateTime startDate = DateUtil.GetJavaDate(Math.Floor(start));
            int direction = workdays < 0 ? -1 : 1;
            var endDate=startDate;
            double excelEndDate = DateUtil.GetExcelDate(endDate);
            while (workdays != 0)
            {
                endDate=endDate.AddDays(direction);
                excelEndDate += direction;
                if (!isWeekend(endDate, weekendDays) && !isHoliday(excelEndDate, holidays))
                {
                    workdays -= direction;
                }
            }
            return endDate;
        }

        private static bool isWeekend(DateTime date, IList<int> weekendDays)
        {
            return weekendDays.Contains(((int)date.DayOfWeek) + 1);
        }

        /**
     * @param aDate a given date.
     * @param holidays an array of holidays.
     * @return <code>true</code> if date is a holiday, <code>false</code> otherwise.
     */
        protected bool isHoliday(double aDate, double[] holidays)
        {
            foreach (double holiday in holidays)
            {
                // Excel drops the time of day of a holiday
                if (Math.Floor(holiday) == Math.Floor(aDate))
                {
                    return true;
                }
            }
            return false;
        }
        public List<int> GetValidWeekendTypes()
        {
            return new List<int>(weekendTypeMap.Keys);
        }

        /**
         * Reads the weekend argument of WORKDAY.INTL: a weekend number, or a string of
         * seven 0/1 characters for Monday to Sunday where 1 is a weekend day.
         *
         * @return the weekend days, 1 (Sunday) to 7 (Saturday).
         * @throws EvaluationException #VALUE! for an invalid string, #NUM! for an unknown number.
         */
        internal static List<int> EvaluateWeekendArg(ValueEval arg, int srcCellRow, int srcCellCol)
        {
            if (arg == MissingArgEval.instance)
            {
                return new List<int>(weekendTypeMap[1]);
            }
            ValueEval ve = OperandResolver.GetSingleValue(arg, srcCellRow, srcCellCol);
            if (ve is StringEval se)
            {
                string mask = se.StringValue;
                if (mask.Length != 7)
                {
                    throw new EvaluationException(ErrorEval.VALUE_INVALID);
                }
                List<int> days = new List<int>();
                for (int i = 0; i < 7; i++)
                {
                    if (mask[i] == '1')
                    {
                        // the string starts on Monday (2), Sunday is 1
                        days.Add(i == 6 ? 1 : i + 2);
                    }
                    else if (mask[i] != '0')
                    {
                        throw new EvaluationException(ErrorEval.VALUE_INVALID);
                    }
                }
                return days;
            }
            int weekendType = (int)OperandResolver.CoerceValueToDouble(ve);
            if (!weekendTypeMap.TryGetValue(weekendType, out List<int> value))
            {
                throw new EvaluationException(ErrorEval.NUM_ERROR);
            }
            return new List<int>(value);
        }
        /**
         * Calculates how many days of week past between a start and an end date.
         * 
         * @param start start date.
         * @param end end date.
         * @param dayOfWeek a day of week as represented by {@link Calendar} constants.
         * @return how many days of week past in this interval.
         */
        public int PastDaysOfWeek(double start, double end, DayOfWeek dayOfWeek)
        {
            int pastDaysOfWeek = 0;
            int startDay = (int)Math.Floor(start < end ? start : end);
            int endDay = (int)Math.Floor(end > start ? end : start);
            for (; startDay <= endDay; startDay++)
            {
                DateTime today = DateUtil.GetJavaDate(startDay);
                if (today.DayOfWeek == dayOfWeek)
                {
                    pastDaysOfWeek++;
                }
            }
            return start <= end ? pastDaysOfWeek : -pastDaysOfWeek;
        }

        /**
         * Calculates how many holidays in a list are workdays, considering an interval of dates.
         * 
         * @param start start date.
         * @param end end date.
         * @param holidays an array of holidays.
         * @return number of holidays that occur in workdays, between start and end dates.
         */

        protected internal int CalculateNonWeekendHolidays(double start, double end, double[] holidays)
        {
            int nonWeekendHolidays = 0;
            double startDay = Math.Floor(start < end ? start : end);
            double endDay = Math.Floor(end > start ? end : start);
            HashSet<double> counted = new HashSet<double>();
            foreach (double holiday in holidays)
            {
                // Excel drops the time of day of a holiday, and counts a day listed twice once
                double holidayDay = Math.Floor(holiday);
                if (counted.Add(holidayDay) && WorkdayCalculator.IsInARange(startDay, endDay, holidayDay))
                {
                    if (!IsWeekend(holidayDay))
                    {
                        nonWeekendHolidays++;
                    }
                }
            }
            return start <= end ? nonWeekendHolidays : -nonWeekendHolidays;
        }

        /**
         * @param aDate a given date.
         * @return <code>true</code> if date is weekend, <code>false</code> otherwise.
         */

        private static bool IsWeekend(double aDate)
        {
            DateTime date = DateUtil.GetJavaDate(aDate);
            return date.DayOfWeek == DayOfWeek.Saturday || date.DayOfWeek == DayOfWeek.Sunday;
        }

        /**
         * @param aDate a given date.
         * @param holidays an array of holidays.
         * @return <code>true</code> if date is a holiday, <code>false</code> otherwise.
         */

        private static bool IsHoliday(double aDate, double[] holidays)
        {
            foreach (double holiday in holidays)
            {
                // Excel drops the time of day of a holiday
                if (Math.Floor(holiday) == Math.Floor(aDate))
                {
                    return true;
                }
            }
            return false;
        }

        /**
         * @param aDate a given date.
         * @param holidays an array of holidays.
         * @return <code>1</code> is not a workday, <code>0</code> otherwise.
         */
        [Obsolete("will be removed, not used in POI itself")]
        protected internal int IsNonWorkday(double aDate, double[] holidays)
        {
            return IsWeekend(aDate) || IsHoliday(aDate, holidays) ? 1 : 0;
        }

        /**
         * @param start start date.
         * @param end end date.
         * @param aDate a date to be analyzed.
         * @return <code>true</code> if aDate is between start and end dates, <code>false</code> otherwise.
         */

        private static bool IsInARange(double start, double end, double aDate)
        {
            return aDate >= start && aDate <= end;
        }
    }
}
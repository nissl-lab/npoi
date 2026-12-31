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

namespace TestCases.SS.Formula.Functions
{
    using NPOI.HSSF.UserModel;
    using NPOI.SS.UserModel;
    using NUnit.Framework;
    using System;

    /**
     * Tests WORKDAY(start_date, days, [holidays]) Excel function
     * https://support.microsoft.com/en-us/office/workday-function-f764a5b7-05fc-4494-9486-60d494efbf33
     */
    [TestFixture]
    public class TestWorkdayFunc
    {
        [TestCase("WORKDAY(A1,B1)", 2026, 12, 8, TestName = "Workday_WithCellRefs_SkipsWeekend")]
        [TestCase("WORKDAY(A1,5)", 2026, 12, 8, TestName = "Workday_WithLiteralDays_SkipsWeekend")]
        [TestCase("WORKDAY(A1,B1,D1:D6)", 2026, 12, 10, TestName = "Workday_WithHolidayRange_DeduplicatesAndSkipsHolidays")]
        [TestCase("WORKDAY(A1,B1,\"2026/12/1\")", 2026, 12, 8, TestName = "Workday_WithHolidayString_IgnoresHolidayOnStartDate")]
        [TestCase("WORKDAY(A1,B1,)", 2026, 12, 8, TestName = "Workday_WithOmittedHolidays_IgnoresThem")]
        [TestCase("WORKDAY(A1,B1,D5:D6)", 2026, 12, 8, TestName = "Workday_WithBlankHolidayRange_IgnoresIt")]
        public void TestWorkdayFormulas(string formula, int expectedYear, int expectedMonth, int expectedDay)
        {
            using HSSFWorkbook wb = CreateWorkdayWorkbook(out ISheet sheet);

            ICell cellResult = sheet.CreateRow(7).CreateCell(0); // Row 7 (A8)
            HSSFFormulaEvaluator evaluator = new HSSFFormulaEvaluator(wb);

            cellResult.SetCellFormula(formula);
            CellValue result = evaluator.Evaluate(cellResult);

            DateTime expectedDate = new DateTime(expectedYear, expectedMonth, expectedDay);

            Assert.That(result.CellType, Is.EqualTo(CellType.Numeric));
            Assert.That(result.NumberValue, Is.EqualTo(DateUtil.GetExcelDate(expectedDate)).Within(0.0001));
        }

        [TestCase("WORKDAY(A1,B1,D1:D7)", "#DIV/0!", TestName = "Workday_WithErrorInHolidayRange_PropagatesDiv0Error")]
        [TestCase("WORKDAY(A1,B1,\"invalid-date\")", "#VALUE!", TestName = "Workday_WithInvalidDateString_ReturnsValueError")]
        [TestCase("WORKDAY(A1,B1,D9)", "#N/A", TestName = "Workday_WithNAInHolidayCell_PropagatesNAError")]
        [TestCase("WORKDAY(A1,B1,D9:D9)", "#N/A", TestName = "Workday_WithNAInHolidayRange_PropagatesNAError")]
        [TestCase("WORKDAY(,B1)", "#N/A", TestName = "Workday_WithOmittedStartDate_ReturnsNAError")]
        [TestCase("WORKDAY(A1,)", "#N/A", TestName = "Workday_WithOmittedDays_ReturnsNAError")]
        [TestCase("WORKDAY(TRUE,B1)", "#VALUE!", TestName = "Workday_WithBooleanStartDate_ReturnsValueError")]
        [TestCase("WORKDAY(A1,TRUE)", "#VALUE!", TestName = "Workday_WithBooleanDays_ReturnsValueError")]
        [TestCase("WORKDAY(A1,B1,TRUE)", "#VALUE!", TestName = "Workday_WithBooleanHoliday_ReturnsValueError")]
        public void TestWorkdayFormulaErrors(string formula, string expectedErrorString)
        {
            using HSSFWorkbook wb = CreateWorkdayWorkbook(out ISheet sheet);

            ICell cellResult = sheet.CreateRow(7).CreateCell(0); // Row 7 (A8), below D1:D7
            HSSFFormulaEvaluator evaluator = new HSSFFormulaEvaluator(wb);

            evaluator.EvaluateAll();
            cellResult.SetCellFormula(formula);
            CellValue result = evaluator.Evaluate(cellResult);

            Assert.That(result.CellType, Is.EqualTo(CellType.Error));
            byte errorCode = FormulaError.ForString(expectedErrorString).Code;
            Assert.That(result.ErrorValue, Is.EqualTo(errorCode));
        }


        private static HSSFWorkbook CreateWorkdayWorkbook(out ISheet sheet)
        {
            HSSFWorkbook wb = new HSSFWorkbook();
            sheet = wb.CreateSheet();

            // Setup Row 0 (A1 = Start Date, B1 = Workdays)
            IRow row0 = sheet.CreateRow(0);
            row0.CreateCell(0).SetCellValue(new DateTime(2026, 12, 1)); // A1: Dec 1, 2026
            row0.CreateCell(1).SetCellValue(5);                         // B1: 5 workdays

            // Setup Holiday Range D1:D7 (Column 3, Rows 0-6)
            row0.CreateCell(3).SetCellValue(new DateTime(2026, 12, 2));               // D1: Active holiday
            sheet.CreateRow(1).CreateCell(3).SetCellValue(new DateTime(2026, 12, 2)); // D2: Duplicate active holiday
            sheet.CreateRow(2).CreateCell(3).SetCellValue(new DateTime(2026, 12, 3)); // D3: Active holiday
            sheet.CreateRow(3).CreateCell(3).SetCellValue(new DateTime(2027, 2, 9));  // D4: Future holiday
                                                                                      // D5, D6 (Rows 4-5) intentionally empty
            sheet.CreateRow(6).CreateCell(3).SetCellFormula("5/0");                   // D7: #DIV/0! error
            sheet.CreateRow(7).CreateCell(3).SetCellValue("not-a-date");              // D8: Text that fails date parsing (#VALUE!)
            sheet.CreateRow(8).CreateCell(3).SetCellFormula("NA()");                  // D9: #N/A

            return wb;
        }
    }
}

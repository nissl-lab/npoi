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

namespace TestCases.SS.Formula.Atp
{
    using NPOI.HSSF.UserModel;
    using NPOI.SS.UserModel;
    using NUnit.Framework;
    using Utils = TestCases.SS.Util.Utils;

    /// <summary>
    /// Expected values are from Excel. 45292 is Monday 2024-01-01.
    /// </summary>
    [TestFixture]
    public class TestWorkdayIntlFunction
    {
        [Test]
        public void TestStepsOneDayAtATime()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,1)", 45293);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,-1)", 45289);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,5)", 45299);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,23)", 45323);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45297,1)", 45299);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45293,-12,1)", 45275);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,10,7)", 45306);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,3,1,{45293,45294,45299})", 45300);
        }

        [Test]
        public void TestSingleWeekendDay()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            // 11 is Sunday only, 12 Monday only, ... 17 Saturday only
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45297,1,11)", 45299);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45297,-1,11)", 45296);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45297,1,17)", 45298);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,10,12)", 45303);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,10,16)", 45304);
        }

        [Test]
        public void TestWeekendString()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            // seven characters for Monday to Sunday, 1 is a weekend day
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,10,\"0000011\")", 45306);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45296,-7,\"0000011\")", 45287);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,10,\"1000001\")", 45304);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,10,\"0000000\")", 45302);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,1,\"1111110\")", 45298);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45296,-7,\"0101010\")", 45284);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,1,\"0000110\",{45293,45294})", 45295);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,0,\"1111111\")", 45292);
            Utils.AssertError(fe, cell, "WORKDAY.INTL(45292,1,\"1111111\")", FormulaError.VALUE);
            Utils.AssertError(fe, cell, "WORKDAY.INTL(45292,1,\"000001\")", FormulaError.VALUE);
            Utils.AssertError(fe, cell, "WORKDAY.INTL(45292,1,\"0000012\")", FormulaError.VALUE);
            Utils.AssertError(fe, cell, "WORKDAY.INTL(45292,1,\"11\")", FormulaError.VALUE);
        }

        [Test]
        public void TestWeekendStringFromCell()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            IRow row = wb.CreateSheet().CreateRow(0);
            row.CreateCell(0).SetCellValue("0000011");
            ICell cell = row.CreateCell(1);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            // the leading zeros are kept, so this is not weekend code 11 (Sunday only, 45303)
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,10,A1)", 45306);
        }

        [Test]
        public void TestOmittedWeekend()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,1,)", 45293);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45297,-3,,{45293})", 45294);
        }

        [Test]
        public void TestOmittedAndBooleanArguments()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45292,1,1,)", 45293);
            Utils.AssertError(fe, cell, "WORKDAY.INTL(,1)", FormulaError.NA);
            Utils.AssertError(fe, cell, "WORKDAY.INTL(45292,)", FormulaError.NA);
            Utils.AssertError(fe, cell, "WORKDAY.INTL(TRUE,1)", FormulaError.VALUE);
            Utils.AssertError(fe, cell, "WORKDAY.INTL(45292,TRUE)", FormulaError.VALUE);
            Utils.AssertError(fe, cell, "WORKDAY.INTL(45292,1,1,TRUE)", FormulaError.VALUE);
        }
    }
}

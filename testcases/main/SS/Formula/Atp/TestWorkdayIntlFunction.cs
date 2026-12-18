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
    }
}

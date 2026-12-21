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

namespace TestCases.SS.Formula.Functions
{
    using NPOI.HSSF.UserModel;
    using NPOI.SS.Formula;
    using NPOI.SS.Formula.Atp;
    using NPOI.SS.Formula.Eval;
    using NPOI.SS.Formula.Functions;
    using NPOI.SS.UserModel;
    using NUnit.Framework;
    using NUnit.Framework.Legacy;
    using Utils = TestCases.SS.Util.Utils;

    /// <summary>
    /// Excel's dates run from serial 0 (shown as 1900-01-00) to 2958465 (9999-12-31). The date functions
    /// used to throw for a serial outside that range, or for a time of day on 9999-12-31, where Excel
    /// reports #NUM! or a result. Ported from apache/poi#1290.
    /// </summary>
    [TestFixture]
    public class TestDateSerialRange
    {
        [Test]
        public void TestMaxSerialIsTheLastDayOf9999()
        {
            ClassicAssert.AreEqual("9999-12-31",
                DateUtil.GetJavaDate(DateUtil.MAX_EXCEL_DATE_SERIAL).ToString("yyyy-MM-dd"));
        }

        [Test]
        public void TestNegativeSerial()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            Utils.AssertError(fe, cell, "DAYS360(-1,5)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "DAYS(-1,0)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "EOMONTH(-1,-1)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "EDATE(-1,0)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "NETWORKDAYS(-1,-1)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "NETWORKDAYS(-1,5)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "NETWORKDAYS(1,10,-1)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "WORKDAY(-1,-1)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "WORKDAY.INTL(-1,-1)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "YEARFRAC(-1,1)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "YEARFRAC(\"-1\",1)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "WEEKDAY(-1)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "DAY(-1)", FormulaError.NUM);
            // a result before 1900-01-00
            Utils.AssertError(fe, cell, "WORKDAY(1,-1)", FormulaError.NUM);
        }

        [Test]
        public void TestSerialBeyondTheLastDayOf9999()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            foreach (string serial in new string[] { "2958466", "1E10", "3E9" })
            {
                Utils.AssertError(fe, cell, "DAYS360(" + serial + ",1)", FormulaError.NUM);
                Utils.AssertError(fe, cell, "DAYS(" + serial + ",0)", FormulaError.NUM);
                Utils.AssertError(fe, cell, "EOMONTH(" + serial + ",0)", FormulaError.NUM);
                Utils.AssertError(fe, cell, "EDATE(" + serial + ",0)", FormulaError.NUM);
                Utils.AssertError(fe, cell, "NETWORKDAYS(1," + serial + ")", FormulaError.NUM);
                Utils.AssertError(fe, cell, "WORKDAY(" + serial + ",1)", FormulaError.NUM);
                Utils.AssertError(fe, cell, "WORKDAY.INTL(" + serial + ",1)", FormulaError.NUM);
                Utils.AssertError(fe, cell, "YEARFRAC(1," + serial + ")", FormulaError.NUM);
                Utils.AssertError(fe, cell, "YEARFRAC(1,\"" + serial + "\")", FormulaError.NUM);
                Utils.AssertError(fe, cell, "WEEKDAY(" + serial + ")", FormulaError.NUM);
                Utils.AssertError(fe, cell, "DAY(" + serial + ")", FormulaError.NUM);
                Utils.AssertError(fe, cell, "MONTH(" + serial + ")", FormulaError.NUM);
                Utils.AssertError(fe, cell, "YEAR(" + serial + ")", FormulaError.NUM);
                Utils.AssertError(fe, cell, "HOUR(" + serial + ")", FormulaError.NUM);
            }
            // a result beyond the last day is #NUM! too
            Utils.AssertError(fe, cell, "EOMONTH(2958465,1)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "EDATE(2958465,1)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "WORKDAY(2958465,1)", FormulaError.NUM);
            Utils.AssertError(fe, cell, "WORKDAY.INTL(2958465,1)", FormulaError.NUM);
            // Excel rounds to the second, so this is 10000-01-01
            Utils.AssertError(fe, cell, "DAY(2958465.999999)", FormulaError.NUM);
        }

        [Test]
        public void TestEdgesOfTheRange()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            // serial 0 is Excel's 1900-01-00
            Utils.AssertDouble(fe, cell, "DAYS360(0,0)", 0);
            Utils.AssertDouble(fe, cell, "DAYS(0,0)", 0);
            Utils.AssertDouble(fe, cell, "EOMONTH(0,0)", 31);
            Utils.AssertDouble(fe, cell, "EDATE(0,0)", 0);
            Utils.AssertDouble(fe, cell, "WORKDAY(0,0)", 0);
            // 9999-12-31, a Friday
            Utils.AssertDouble(fe, cell, "DAY(2958465)", 31);
            Utils.AssertDouble(fe, cell, "DAY(2958465.9)", 31);
            Utils.AssertDouble(fe, cell, "YEAR(2958465)", 9999);
            Utils.AssertDouble(fe, cell, "HOUR(2958465.5)", 12);
            Utils.AssertDouble(fe, cell, "SECOND(2958465.99999)", 59);
            Utils.AssertDouble(fe, cell, "WEEKDAY(2958465)", 6);
            Utils.AssertDouble(fe, cell, "WEEKDAY(2958465.5)", 6);
            Utils.AssertDouble(fe, cell, "EOMONTH(2958465,0)", 2958465);
            Utils.AssertDouble(fe, cell, "EDATE(2958465,0)", 2958465);
            Utils.AssertDouble(fe, cell, "WORKDAY(2958465,0)", 2958465);
            Utils.AssertDouble(fe, cell, "WORKDAY(2958465.5,0)", 2958465);
            Utils.AssertDouble(fe, cell, "WORKDAY(2958463,1)", 2958464);
            Utils.AssertDouble(fe, cell, "DAYS360(2958434,2958465)", 30);
            Utils.AssertDouble(fe, cell, "DAYS360(1,2958465.5)", 2916000);
            Utils.AssertDouble(fe, cell, "YEARFRAC(1,2958465)", 8100);
            // an error argument is passed through rather than turned into #VALUE!
            Utils.AssertError(fe, cell, "NETWORKDAYS(NA(),1)", FormulaError.NA);
            Utils.AssertError(fe, cell, "NETWORKDAYS(1,10,NA())", FormulaError.NA);
            Utils.AssertError(fe, cell, "WORKDAY(NA(),1)", FormulaError.NA);
            Utils.AssertError(fe, cell, "WORKDAY(1,NA())", FormulaError.NA);
            Utils.AssertError(fe, cell, "WORKDAY.INTL(NA(),1)", FormulaError.NA);
            Utils.AssertError(fe, cell, "NETWORKDAYS(\"a\",\"b\")", FormulaError.VALUE);
        }

        [Test]
        public void TestTextDateBefore1900()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            // Excel does not read the text as a date
            Utils.AssertError(fe, cell, "DAYS(\"1899-12-31\",0)", FormulaError.VALUE);
            Utils.AssertError(fe, cell, "DAYS(10,\"1899-12-31\")", FormulaError.VALUE);
            Utils.AssertError(fe, cell, "WORKDAY(\"1899-12-31\",1)", FormulaError.VALUE);
            Utils.AssertError(fe, cell, "NETWORKDAYS(\"1899-12-31\",45292)", FormulaError.VALUE);
            Utils.AssertError(fe, cell, "NETWORKDAYS(\"1000-01-01\",45292)", FormulaError.VALUE);
            Utils.AssertError(fe, cell, "YEARFRAC(\"1899-12-31\",45292)", FormulaError.VALUE);
            Utils.AssertDouble(fe, cell, "DAYS(\"1900-01-02\",\"1900-01-01\")", 1);
        }

        [Test]
        public void TestTimeOfDayInHolidays()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            // Excel drops the time of day of a holiday and of the NETWORKDAYS dates
            Utils.AssertDouble(fe, cell, "WORKDAY(45000,1,45001.7)", 45002);
            Utils.AssertDouble(fe, cell, "WORKDAY(45002,-1,45001.7)", 45000);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45000,5,11,45006.7)", 45007);
            Utils.AssertDouble(fe, cell, "NETWORKDAYS(45000,45002,45002.5)", 2);
            Utils.AssertDouble(fe, cell, "NETWORKDAYS(45000.7,45001.2)", 2);
            Utils.AssertDouble(fe, cell, "NETWORKDAYS(45000.7,45001.2,45001.9)", 1);
            Utils.AssertDouble(fe, cell, "NETWORKDAYS(2958455,2958465,2958465.5)", 8);
            Utils.AssertDouble(fe, cell, "NETWORKDAYS(2958465.5,2958465.5,2958465.5)", 0);
        }

        [Test]
        public void TestHolidayListedTwice()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            // Excel counts a day once, also when two times of day on it are listed
            Utils.AssertDouble(fe, cell, "NETWORKDAYS(45292,45292,{45292,45292.5})", 0);
            Utils.AssertDouble(fe, cell, "NETWORKDAYS(45292,45292,{45292,45292})", 0);
            Utils.AssertDouble(fe, cell, "NETWORKDAYS(45292,45292,{45292.2,45292.8})", 0);
            Utils.AssertDouble(fe, cell, "NETWORKDAYS(45292,45294,{45292,45292.5})", 2);
            Utils.AssertDouble(fe, cell, "WORKDAY(45291,2,{45292,45292.5})", 45294);
            Utils.AssertDouble(fe, cell, "WORKDAY.INTL(45291,2,1,{45292,45292.5})", 45294);
        }

        [Test]
        public void TestNetworkdaysTimesOnOneDay()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            // a later time on the same day is not a reversed range
            Utils.AssertDouble(fe, cell, "NETWORKDAYS(45292.8,45292.2)", 1);
            Utils.AssertDouble(fe, cell, "NETWORKDAYS(45292.2,45292.8)", 1);
            Utils.AssertDouble(fe, cell, "NETWORKDAYS(45297.8,45297.2)", 0);
        }

        [Test]
        public void TestTextDateIn9999()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            Utils.AssertDouble(fe, cell, "WORKDAY(\"9999-12-31\",0)", 2958465);
            Utils.AssertDouble(fe, cell, "WORKDAY(\"9999-12-30\",0)", 2958464);
            Utils.AssertDouble(fe, cell, "NETWORKDAYS(\"9999-12-31\",2958465)", 1);
        }

        [Test]
        public void TestNaNSerial()
        {
            OperationEvaluationContext ec = new OperationEvaluationContext(null, null, 1, 1, 1, null);
            ValueEval nan = new NumberEval(double.NaN);
            ValueEval one = new NumberEval(1);
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, CalendarFieldFunction.DAY.Evaluate(new ValueEval[] { nan }, 1, 1));
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, CalendarFieldFunction.HOUR.Evaluate(new ValueEval[] { nan }, 1, 1));
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, WeekdayFunc.instance.Evaluate(new ValueEval[] { nan }, 1, 1));
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, YearFrac.instance.Evaluate(new ValueEval[] { nan, one }, ec));
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, YearFrac.instance.Evaluate(new ValueEval[] { nan, nan }, ec));
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, WorkdayFunction.instance.Evaluate(new ValueEval[] { nan, one }, ec));
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, WorkdayIntlFunction.instance.Evaluate(new ValueEval[] { nan, one }, ec));
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, NetworkdaysFunction.instance.Evaluate(new ValueEval[] { one, nan }, ec));
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, Days.Instance.Evaluate(new ValueEval[] { nan, one }, ec));
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, EOMonth.instance.Evaluate(new ValueEval[] { nan, one }, ec));
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, EOMonth.instance.Evaluate(new ValueEval[] { one, nan }, ec));
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, new Days360().Evaluate(new ValueEval[] { nan, one }, 1, 1));
        }
    }
}

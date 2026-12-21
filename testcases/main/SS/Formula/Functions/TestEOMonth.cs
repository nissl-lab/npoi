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
    using System;
    using NPOI.SS.Formula;
    using NPOI.SS.Formula.Eval;
    using NPOI.SS.Formula.Functions;
    using NPOI.SS.UserModel;
    using NUnit.Framework;using NUnit.Framework.Legacy;
    [TestFixture]
    public class TestEOMonth
    {

        private static double DATE_1900_01_01 = 1.0;
        private static double DATE_1900_01_31 = 31.0;
        private static double DATE_1900_02_28 = 59.0;
        private static double DATE_1902_09_26 = 1000.0;
        private static double DATE_1902_09_30 = 1004.0;
        private static double DATE_2034_06_09 = 49104.0;
        private static double DATE_2034_06_30 = 49125.0;
        private static double DATE_2034_07_31 = 49156.0;

        private FreeRefFunction eOMonth = EOMonth.instance;
        private OperationEvaluationContext ec = new OperationEvaluationContext(null, null, 0, 0, 0, null);

        [Test]
        public void TestEOMonthProperValues()
        {
            // verify some border-case combinations of startDate and month-increase
            CheckValue(DATE_1900_01_01, 0, DATE_1900_01_31);
            CheckValue(DATE_1900_01_01, 1, DATE_1900_02_28);
            CheckValue(DATE_1902_09_26, 0, DATE_1902_09_30);
            CheckValue(DATE_2034_06_09, 0, DATE_2034_06_30);
            CheckValue(DATE_2034_06_09, 1, DATE_2034_07_31);
        }

        [Test]
        public void TestEOMonthBadDateValues()
        {
            // Excel returns #NUM! for a month before January 1900
            CheckError(new NumberEval(0.0), new NumberEval(-2), FormulaError.NUM);
            CheckError(new NumberEval(0.0), new NumberEval(-3), FormulaError.NUM);
            CheckError(new NumberEval(DATE_1900_01_31), new NumberEval(-1), FormulaError.NUM);
            CheckError(new NumberEval(0.5), new NumberEval(-1.5), FormulaError.NUM);
        }

        [Test]
        public void TestEOMonthOutOfRange()
        {
            // the start date must be in 0..2958465 (9999-12-31), checked before the months
            CheckError(new NumberEval(-1), new NumberEval(0), FormulaError.NUM);
            CheckError(new NumberEval(-0.5), new NumberEval(0), FormulaError.NUM);
            CheckError(new NumberEval(2958466), new NumberEval(-1), FormulaError.NUM);
            CheckError(new NumberEval(-1), new StringEval("abc"), FormulaError.NUM);
            CheckError(new NumberEval(2958466), BoolEval.TRUE, FormulaError.NUM);

            // the result must not be after December 9999
            CheckError(new NumberEval(2958465), new NumberEval(1), FormulaError.NUM);
            CheckError(new NumberEval(45000), new NumberEval(119987), FormulaError.NUM);
            CheckError(new NumberEval(45000), new NumberEval(1200000), FormulaError.NUM);
            CheckError(new NumberEval(45000), new NumberEval(-120000), FormulaError.NUM);

            CheckValue(2958465.5, 0, 2958465);
            CheckValue(2958465, -1199, 2921972);
            CheckValue(45000.75, -1199, 8521);
        }

        [Test]
        public void TestEOMonthBooleans()
        {
            CheckError(BoolEval.TRUE, new NumberEval(0), FormulaError.VALUE);
            CheckError(BoolEval.FALSE, new NumberEval(1), FormulaError.VALUE);
            CheckError(new NumberEval(45000), BoolEval.TRUE, FormulaError.VALUE);
            CheckError(new NumberEval(45000), new RefEvalImplementation(BoolEval.FALSE), FormulaError.VALUE);
            CheckError(new RefEvalImplementation(BoolEval.TRUE), new NumberEval(0), FormulaError.VALUE);
        }

        [Test]
        public void TestEOMonthFebruary1900()
        {
            // serial 60 is Excel's February 29, 1900; the end of February 1900 is still 59
            CheckValue(60, 0, 59);
            CheckValue(60, 2, 121);
            CheckValue(59.9, 1, 91);
            CheckValue(61, 1, 121);
            CheckValue(31, 1, DATE_1900_02_28);
        }

        private void CheckError(ValueEval startDate, ValueEval months, FormulaError expected)
        {
            ValueEval result = eOMonth.Evaluate(new ValueEval[] { startDate, months }, ec);
            ClassicAssert.IsTrue(result is ErrorEval, "Expected " + expected.String + " but got " + result);
            ClassicAssert.AreEqual(expected.Code, ((ErrorEval)result).ErrorCode);
        }

        private void CheckValue(double startDate, double monthInc, double expectedResult)
        {
            ValueEval[] ve = new ValueEval[] { new NumberEval(startDate), new NumberEval(monthInc) };
            NumberEval result = (NumberEval)eOMonth.Evaluate(ve, ec);
            ClassicAssert.AreEqual(expectedResult, result.NumberValue);
        }

        [Test]
        public void TestEOMonthZeroDate()
        {
            NumberEval result = (NumberEval)eOMonth.Evaluate(new ValueEval[] { new NumberEval(0), new NumberEval(0) }, ec);
            ClassicAssert.AreEqual(DATE_1900_01_31, result.NumberValue, "0 startDate is 1900-01-00");

            result = (NumberEval)eOMonth.Evaluate(new ValueEval[] { new NumberEval(0), new NumberEval(1) }, ec);
            ClassicAssert.AreEqual(DATE_1900_02_28, result.NumberValue, "0 startDate is 1900-01-00");
        }

        [Test]
        public void TestEOMonthInvalidArguments()
        {
            ValueEval result = eOMonth.Evaluate(new ValueEval[] { new NumberEval(DATE_1902_09_26) }, ec);
            ClassicAssert.IsTrue(result is ErrorEval);
            ClassicAssert.AreEqual(FormulaError.VALUE.Code, ((ErrorEval)result).ErrorCode);

            result = eOMonth.Evaluate(new ValueEval[] { new StringEval("a"), new StringEval("b") }, ec);
            ClassicAssert.IsTrue(result is ErrorEval);
            ClassicAssert.AreEqual(FormulaError.VALUE.Code, ((ErrorEval)result).ErrorCode);
        }
        [Test]
        public void CheckOffset()
        {
            for (int offset = -12; offset <= 12; offset++)
            {
                DateTime startDate = DateTime.Now;
                //the month
                DateTime expDate = startDate.AddMonths(offset);
                //next month
                expDate = expDate.AddMonths(1);
                //first day of next month
                expDate = new DateTime(expDate.Year, expDate.Month, 1);
                //last day of the month
                expDate = expDate.AddDays(-1);

                ValueEval[] ve = {
                new NumberEval(DateUtil.GetExcelDate(startDate)),
                new NumberEval(offset)
                };
                NumberEval result = (NumberEval)eOMonth.Evaluate(ve, ec);
                DateTime actDate = DateUtil.GetJavaDate(result.NumberValue);

                ClassicAssert.AreEqual(expDate, actDate);
            }
        }

        [Test]
        public void TestEOMonthIncrease()
        {
            CheckOffset(DateTime.Now, 2);
        }

        [Test]
        public void TestEOMonthDecrease()
        {
            CheckOffset(DateTime.Now, -2);
        }

        private void CheckOffset(DateTime startDate, int offset)
        {
            NumberEval result = (NumberEval)eOMonth.Evaluate(new ValueEval[] { new NumberEval(DateUtil.GetExcelDate(startDate)), new NumberEval(offset) }, ec);
            DateTime resultDate = DateUtil.GetJavaDate(result.NumberValue);

            //the month
            DateTime dtEnd = startDate.AddMonths(offset);
            //next month
            dtEnd = dtEnd.AddMonths(1);
            //first day of next month
            dtEnd = new DateTime(dtEnd.Year, dtEnd.Month, 1);
            //last day of the month
            dtEnd = dtEnd.AddDays(-1);
            ClassicAssert.AreEqual(dtEnd, resultDate);
        }

        [Test]
        public void TestBug56688()
        {
            ValueEval[] ve = new ValueEval[] { new NumberEval(DATE_1902_09_26), new RefEvalImplementation(new NumberEval(0)) };
            NumberEval result = (NumberEval)eOMonth.Evaluate(ve, ec);
            ClassicAssert.AreEqual(DATE_1902_09_30, result.NumberValue);
        }

        [Test]
        public void TestRefEvalStartDate()
        {
            ValueEval[] ve = new ValueEval[] { new RefEvalImplementation(new NumberEval(DATE_1902_09_26)), new NumberEval(0) };
            NumberEval result = (NumberEval)eOMonth.Evaluate(ve, ec);
            ClassicAssert.AreEqual(DATE_1902_09_30, result.NumberValue);
        }

        [Test]
        public void TestEOMonthBlankValueEval()
        {
            ValueEval[] ve = new ValueEval[] { BlankEval.instance, new NumberEval(0) };
            NumberEval Evaluate = (NumberEval)eOMonth.Evaluate(ve, ec);
            ClassicAssert.AreEqual(DATE_1900_01_31, Evaluate.NumberValue, "Blank is handled as 0");
        }

        [Test]
        public void TestEOMonthBlankRefValueEval()
        {
            ValueEval[] ve1 = new ValueEval[] { new RefEvalImplementation(BlankEval.instance), new NumberEval(1) };
            NumberEval result = (NumberEval)eOMonth.Evaluate(ve1, ec);
            ClassicAssert.AreEqual(DATE_1900_02_28, result.NumberValue, "Blank is handled as 0");

            ValueEval[] ve2 = { new NumberEval(1), new RefEvalImplementation(BlankEval.instance) };
            result = (NumberEval)eOMonth.Evaluate(ve2, ec);
            ClassicAssert.AreEqual(DATE_1900_01_31, result.NumberValue, "Blank is handled as 0");
        }
    }

}
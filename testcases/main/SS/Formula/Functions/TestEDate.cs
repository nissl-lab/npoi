using System;
using NPOI.SS.Formula.Eval;
using NPOI.SS.Formula.Functions;
using NPOI.SS.UserModel;
using NUnit.Framework;using NUnit.Framework.Legacy;

namespace TestCases.SS.Formula.Functions
{
    [TestFixture]
    public class TestEDate
    {
        [Test]
        public void TestEDateProperValues()
        {
            // verify some border-case combinations of startDate and month-increase
            checkValue(1000, 0, 1000d);
            checkValue(1, 0, 1d);
            checkValue(0, 1, 31d);
            checkValue(1, 1, 32d);
            checkValue(0, 0, 0d);
            checkError(0, -2, ErrorEval.NUM_ERROR);
            checkError(0, -3, ErrorEval.NUM_ERROR);
            checkValue(49104, 0, 49104d);
            checkValue(49104, 1, 49134d);
        }

        [Test]
        public void TestEDateMatchesExcel()
        {
            // the time of day is dropped
            checkValue(45000.75, 1, 45031d);
            checkValue(45000.75, 100, 48044d);
            checkValue(0.5, 0, 0d);
            checkValue(2958465.5, 0, 2958465d);
            // months are truncated
            checkValue(45000, 1.9, 45031d);
            checkValue(45000, -1.9, 44972d);
            // 1900 calendar: 0 is January 0 and 60 is February 29
            checkValue(0, 2, 60d);
            checkValue(0, 12, 366d);
            checkValue(31, 1, 59d);
            checkValue(59, 1, 88d);
            checkValue(60, -1, 29d);
            checkValue(60, 1, 89d);
            checkValue(60, 12, 425d);
            checkValue(61, -1, 32d);
            checkValue(45322, 1, 45351d);
            checkValue(2958100, 12, 2958465d);
            // dates outside 1900-01-00 .. 9999-12-31
            checkError(1, -1, ErrorEval.NUM_ERROR);
            checkError(59, -2, ErrorEval.NUM_ERROR);
            checkError(-1, 0, ErrorEval.NUM_ERROR);
            checkError(-0.5, 1, ErrorEval.NUM_ERROR);
            checkError(2958466, 0, ErrorEval.NUM_ERROR);
            checkError(1e20, 0, ErrorEval.NUM_ERROR);
            checkError(2958465, 1, ErrorEval.NUM_ERROR);
            checkError(45000, 119987, ErrorEval.NUM_ERROR);
            checkError(45000, 1e20, ErrorEval.NUM_ERROR);
            checkError(double.NaN, 0, ErrorEval.NUM_ERROR);
            checkError(45000, double.NaN, ErrorEval.NUM_ERROR);
        }

        private void checkValue(double startDate, double monthInc, double expectedResult)
        {
            EDate eDate = new EDate();
            NumberEval result = (NumberEval)eDate.Evaluate(new ValueEval[] { new NumberEval(startDate), new NumberEval(monthInc) }, null);
            ClassicAssert.AreEqual(expectedResult, result.NumberValue);
        }

        private void checkError(double startDate, double monthInc, ErrorEval expectedError)
        {
            EDate eDate = new EDate();
            ValueEval result = eDate.Evaluate(new ValueEval[] { new NumberEval(startDate), new NumberEval(monthInc) }, null);
            ClassicAssert.AreEqual(expectedError, result);
        }
        [Test]
        public void TestEDateInvalidValues()
        {
            EDate eDate = (EDate)EDate.Instance;
            ErrorEval result = (ErrorEval)eDate.Evaluate(new ValueEval[] { new NumberEval(1000) }, null);
            ClassicAssert.AreEqual(FormulaError.VALUE.Code, result.ErrorCode);
        }
        [Test]
        public void TestEDateIncrease()
        {
            EDate eDate = (EDate)EDate.Instance;
            DateTime startDate = DateTime.Now;
            int offset = 2;
            NumberEval result = (NumberEval)eDate.Evaluate(new ValueEval[] { new NumberEval(DateUtil.GetExcelDate(startDate)), new NumberEval(offset) }, null);
            DateTime resultDate = DateUtil.GetJavaDate(result.NumberValue);
            CompareDateTimes(resultDate, startDate.Date.AddMonths(offset));

        }
        private void CompareDateTimes(DateTime a, DateTime b)
        {
            ClassicAssert.AreEqual(a.Year, b.Year);
            ClassicAssert.AreEqual(a.Month, b.Month);
            ClassicAssert.AreEqual(a.Day, b.Day);
            ClassicAssert.AreEqual(a.Hour, b.Hour);
            ClassicAssert.AreEqual(a.Minute, b.Minute);
            ClassicAssert.AreEqual(a.Second, b.Second, delta: 1); // can shift during tests
        }
        [Test]
        public void TestEDateDecrease()
        {
            EDate eDate = (EDate)EDate.Instance;
            DateTime startDate = DateTime.Now;
            int offset = -2;
            NumberEval result = (NumberEval)eDate.Evaluate(new ValueEval[] { new NumberEval(DateUtil.GetExcelDate(startDate)), new NumberEval(offset) }, null);
            DateTime resultDate = DateUtil.GetJavaDate(result.NumberValue);

            CompareDateTimes(resultDate, startDate.Date.AddMonths(offset));
            
        }

        [Test]
        public void TestBug56688()
        {
            EDate eDate = new EDate();
            NumberEval result = (NumberEval)eDate.Evaluate(new ValueEval[] { new NumberEval(1000), new RefEvalImplementation(new NumberEval(0)) }, null);
            ClassicAssert.AreEqual(1000d, result.NumberValue);
        }

        [Test]
        public void TestRefEvalStartDate()
        {
            EDate eDate = new EDate();
            NumberEval result = (NumberEval)eDate.Evaluate(new ValueEval[] { new RefEvalImplementation(new NumberEval(1000)), new NumberEval(0) }, null);
            ClassicAssert.AreEqual(1000d, result.NumberValue);
        }
        private class ValueEval1 : ValueEval
        {

        }
        [Test]
        public void TestEDateInvalidValueEval()
        {
            ValueEval Evaluate = new EDate().Evaluate(new ValueEval[] { new ValueEval1() { }, new NumberEval(0) }, null);
            ClassicAssert.IsTrue(Evaluate is ErrorEval);
            ClassicAssert.AreEqual(ErrorEval.VALUE_INVALID, Evaluate);
        }

        [Test]
        public void TestEDateBlankValueEval()
        {
            NumberEval Evaluate = (NumberEval)new EDate().Evaluate(new ValueEval[] { BlankEval.instance, new NumberEval(0) }, null);
            ClassicAssert.AreEqual(0d, Evaluate.NumberValue);
        }

        [Test]
        public void TestEDateBlankRefValueEval()
        {
            EDate eDate = new EDate();
            NumberEval result = (NumberEval)eDate.Evaluate(new ValueEval[] { new RefEvalImplementation(BlankEval.instance), new NumberEval(0) }, null);
            ClassicAssert.AreEqual(0d, result.NumberValue, "Blank start date is 0, as in Excel");

            result = (NumberEval)eDate.Evaluate(new ValueEval[] { new NumberEval(1), new RefEvalImplementation(BlankEval.instance) }, null);
            ClassicAssert.AreEqual(1.0d, result.NumberValue, "Blank is handled as 0 otherwise");
        }

    }
}

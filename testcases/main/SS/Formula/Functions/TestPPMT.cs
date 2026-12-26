/*
 *  ====================================================================
 *    Licensed to the Apache Software Foundation (ASF) under one or more
 *    contributor license agreements.  See the NOTICE file distributed with
 *    this work for Additional information regarding copyright ownership.
 *    The ASF licenses this file to You under the Apache License, Version 2.0
 *    (the "License"); you may not use this file except in compliance with
 *    the License.  You may obtain a copy of the License at
 *
 *        http://www.apache.org/licenses/LICENSE-2.0
 *
 *    Unless required by applicable law or agreed to in writing, software
 *    distributed under the License is distributed on an "AS IS" BASIS,
 *    WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 *    See the License for the specific language governing permissions and
 *    limitations under the License.
 * ====================================================================
 */

namespace TestCases.SS.Formula.Functions
{
    using NPOI.HSSF.UserModel;
    using NPOI.SS.Formula.Eval;
    using NPOI.SS.Formula.Functions;
    using NPOI.SS.UserModel;
    using NUnit.Framework;using NUnit.Framework.Legacy;
    using TestCases.HSSF;

    /**
     * Test cases for PPMT()
     *
     */
    [TestFixture]
    public class TestPPMT
    {


        /**
         *  http://office.microsoft.com/en-001/excel-help/ppmt-function-HP010342774.aspx
         */
        [Test]
        public void TestFromFile()
        {

            HSSFWorkbook wb = HSSFTestDataSamples.OpenSampleWorkbook("finance.xls");
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);

            ISheet example1 = wb.GetSheet("PPMT");
            ICell ex1cell1 = example1.GetRow(5).GetCell(0);
            fe.Evaluate(ex1cell1);
            ClassicAssert.AreEqual(-75.62, ex1cell1.NumericCellValue, 0.1);

            ICell ex1cell2 = example1.GetRow(16).GetCell(0);
            fe.Evaluate(ex1cell2);
            ClassicAssert.AreEqual(-27598.05, ex1cell2.NumericCellValue, 0.1);

        }

        [Test]
        public void TestFutureValueAndType()
        {
            ConfirmValue(-299.41014550087743, 0.08, 10, 24, 10000);
            ConfirmValue(-203.77351404932824, 0.08, 5, 24, 10000, 0);
            ConfirmValue(-359.2921746010529, 0.08, 10, 24, 10000, 2000);
            ConfirmValue(-277.2316162045156, 0.08, 10, 24, 10000, 0, 1);
            ConfirmValue(-332.6779394454188, 0.08, 10, 24, 10000, 2000, 1);
            ConfirmValue(-332.6779394454188, 0.08, 10, 24, 10000, 2000, -1);
            ConfirmValue(-907.1625363357336, 0.08, 1, 24, 10000, 2000, 1);
        }

        [Test]
        public void TestMissingOptionalArguments()
        {
            ValueEval[] args = { new NumberEval(0.08), new NumberEval(10), new NumberEval(24),
                new NumberEval(10000), MissingArgEval.instance, new NumberEval(1) };
            ValueEval result = new PPMT().Evaluate(args, 0, 0);
            ClassicAssert.IsInstanceOf<NumberEval>(result);
            ClassicAssert.AreEqual(-277.2316162045156, ((NumberEval)result).NumberValue, 1e-9);
        }

        [Test]
        public void TestOptionalArgumentsInFormula()
        {
            HSSFWorkbook wb = new HSSFWorkbook();
            IRow row = wb.CreateSheet().CreateRow(0);
            row.CreateCell(2).SetCellValue(1);
            row.CreateCell(3).SetCellValue(2000);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            ICell cell = row.CreateCell(0);
            SS.Util.Utils.AssertDouble(fe, cell, "PPMT(0.08,10,24,10000,,1)", -277.2316162045156, 1e-9);
            SS.Util.Utils.AssertDouble(fe, cell, "PPMT(0.08,10,24,10000,B1,C1)", -277.2316162045156, 1e-9);
            SS.Util.Utils.AssertDouble(fe, cell, "PPMT(0.08,10,24,10000,D1)", -359.2921746010529, 1e-9);
        }

        [Test]
        public void TestWrongNumberOfArguments()
        {
            ValueEval[] three = { new NumberEval(0.08), new NumberEval(10), new NumberEval(24) };
            ClassicAssert.AreEqual(ErrorEval.VALUE_INVALID, new PPMT().Evaluate(three, 0, 0));
            ValueEval[] seven = { new NumberEval(0.08), new NumberEval(10), new NumberEval(24),
                new NumberEval(10000), new NumberEval(0), new NumberEval(0), new NumberEval(0) };
            ClassicAssert.AreEqual(ErrorEval.VALUE_INVALID, new PPMT().Evaluate(seven, 0, 0));
        }

        [Test]
        public void TestPeriodOutOfRange()
        {
            ConfirmNumError(0.1, 4, 3, 1000);
            ConfirmNumError(0.1, 0, 3, 1000);
            ConfirmNumError(0.1, 4, 3, 1000, 0, 1);
            ConfirmNumError(0.08, 1, 0, 10000, 0, 1);
            ConfirmNumError(0.1, 4.9, 3.9, 1000);
            ConfirmNumError(0.1, 0.999, 3, 1000);
        }

        [Test]
        public void TestFractionalPeriods()
        {
            // expected values from Excel, which shows them to 2 decimal places
            ConfirmApproximately(-336.14, 0.1, 4, 3.5, 1000);
            ConfirmApproximately(-2048.81, 0.1, 1, 0.5, 1000);
            ConfirmApproximately(-365.56, 0.1, 1, 3, 1000, 0, 1);

            ClassicAssert.IsNaN(Finance.PPMT(0.1, 4, 3, 1000));
            ClassicAssert.AreEqual(-336.14, Finance.PPMT(0.1, 4.0, 3.5, 1000, 0, 0), 0.005);
        }

        private static void ConfirmNumError(params double[] args)
        {
            ValueEval[] evals = new ValueEval[args.Length];
            for (int i = 0; i < args.Length; i++)
            {
                evals[i] = new NumberEval(args[i]);
            }
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, new PPMT().Evaluate(evals, 0, 0));
        }

        private static void ConfirmApproximately(double expected, params double[] args)
        {
            ValueEval[] evals = new ValueEval[args.Length];
            for (int i = 0; i < args.Length; i++)
            {
                evals[i] = new NumberEval(args[i]);
            }
            ValueEval result = new PPMT().Evaluate(evals, 0, 0);
            ClassicAssert.IsInstanceOf<NumberEval>(result);
            ClassicAssert.AreEqual(expected, ((NumberEval)result).NumberValue, 0.005);
        }

        private static void ConfirmValue(double expected, params double[] args)
        {
            ValueEval[] evals = new ValueEval[args.Length];
            for (int i = 0; i < args.Length; i++)
            {
                evals[i] = new NumberEval(args[i]);
            }
            ValueEval result = new PPMT().Evaluate(evals, 0, 0);
            ClassicAssert.IsInstanceOf<NumberEval>(result);
            ClassicAssert.AreEqual(expected, ((NumberEval)result).NumberValue, 1e-9);
        }
    }

}
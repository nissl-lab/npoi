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
     * Test cases for IPMT()
     *
     */
    [TestFixture]
    public class TestIPMT
    {


        /**
         *  from http://office.microsoft.com/en-001/excel-help/ipmt-HP005209145.aspx
         */
        [Test]
        public void TestFromFile()
        {

            HSSFWorkbook wb = HSSFTestDataSamples.OpenSampleWorkbook("finance.xls");
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);

            ISheet example1 = wb.GetSheet("IPMT");
            ICell ex1cell1 = example1.GetRow(6).GetCell(0);
            fe.Evaluate(ex1cell1);
            ClassicAssert.AreEqual(-22.41, ex1cell1.NumericCellValue, 0.1);

            ICell ex1cell2 = example1.GetRow(7).GetCell(0);
            fe.Evaluate(ex1cell2);
            ClassicAssert.AreEqual(-292.45, ex1cell2.NumericCellValue, 0.1);

        }

        [Test]
        public void TestFutureValueAndType()
        {
            ConfirmValue(-412.0850242655112, 0.05 / 12, 10, 360, 100000);
            ConfirmValue(-412.0850242655112, 0.05 / 12, 10, 360, 100000, 0);
            ConfirmValue(-410.37512789926427, 0.05 / 12, 10, 360, 100000, 0, 1);
            ConfirmValue(-620.4433646415396, 0.08, 10, 24, 10000, 2000);
            ConfirmValue(-574.4845968903148, 0.08, 10, 24, 10000, 2000, 1);
            ConfirmValue(-574.4845968903148, 0.08, 10, 24, 10000, 2000, 2);
            ConfirmValue(0, 0.08, 1, 24, 10000, 2000, 1);
            ConfirmValue(-800, 0.08, 1, 24, 10000, 2000, 0);
        }

        [Test]
        public void TestMissingOptionalArguments()
        {
            ValueEval[] args = { new NumberEval(0.05 / 12), new NumberEval(10), new NumberEval(360),
                new NumberEval(100000), MissingArgEval.instance, new NumberEval(1) };
            ValueEval result = new IPMT().Evaluate(args, 0, 0);
            ClassicAssert.IsInstanceOf<NumberEval>(result);
            ClassicAssert.AreEqual(-410.37512789926427, ((NumberEval)result).NumberValue, 1e-9);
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
            SS.Util.Utils.AssertDouble(fe, cell, "IPMT(0.05/12,10,360,100000,,1)", -410.37512789926427, 1e-9);
            SS.Util.Utils.AssertDouble(fe, cell, "IPMT(0.05/12,10,360,100000,B1,C1)", -410.37512789926427, 1e-9);
            SS.Util.Utils.AssertDouble(fe, cell, "IPMT(0.08,10,24,10000,D1)", -620.4433646415396, 1e-9);
        }

        [Test]
        public void TestWrongNumberOfArguments()
        {
            ValueEval[] three = { new NumberEval(0.08), new NumberEval(10), new NumberEval(24) };
            ClassicAssert.AreEqual(ErrorEval.VALUE_INVALID, new IPMT().Evaluate(three, 0, 0));
            ValueEval[] seven = { new NumberEval(0.08), new NumberEval(10), new NumberEval(24),
                new NumberEval(10000), new NumberEval(0), new NumberEval(0), new NumberEval(0) };
            ClassicAssert.AreEqual(ErrorEval.VALUE_INVALID, new IPMT().Evaluate(seven, 0, 0));
        }

        [Test]
        public void TestPeriodOutOfRange()
        {
            ConfirmNumError(0.08, 1, 0, 10000, 0, 1);
            ConfirmNumError(0.1, 0, 3, 1000);
            ConfirmNumError(0.1, 4, 3, 1000);
            ConfirmNumError(0.1, 4, 3, 1000, 0, 1);
            ConfirmNumError(0.1, -1, 3, 1000);
            ConfirmValue(0, 0.1, 1, 3, 1000, 0, 1);
            ConfirmValue(-100, 0.1, 1, 3, 1000);
            ConfirmValue(-36.55589123867069, 0.1, 3, 3, 1000);
        }

        [Test]
        public void TestFractionalPeriods()
        {
            // expected values from Excel, which shows them to 2 decimal places
            ConfirmApproximately(-18.71, 0.1, 3.5, 3, 1000);
            ConfirmApproximately(-85.25, 0.1, 1.5, 3, 1000);
            ConfirmApproximately(-46.96, 0.1, 3, 3.5, 1000);
            ConfirmApproximately(-3.81, 0.1, 3.9, 3, 1000);
            ConfirmApproximately(-0.38, 0.1, 3.99, 3, 1000);
            ConfirmApproximately(-25.88, 0.1, 3.7, 3.5, 1000);
            ConfirmApproximately(-16.41, 0.1, 4, 3.5, 1000);
            ConfirmApproximately(-12.05, 0.1, 4.5, 3.9, 1000);
            ConfirmApproximately(-0.31, 0.1, 4.89, 3.9, 1000);
            ConfirmApproximately(-100, 0.1, 1, 0.5, 1000);
            ConfirmApproximately(-100, 0.1, 1, 0.0001, 1000);
            ConfirmApproximately(-77.50, 0.1, 1.5, 3, 1000, 0, 1);
            ConfirmApproximately(-31.76, 0.1, 2, 1.5, 1000, 0, 1);
            ConfirmValue(0, 0.1, 1, 0.5, 1000, 0, 1);

            ConfirmNumError(0.1, 4.9, 3.9, 1000);
            ConfirmNumError(0.1, 0.999, 3, 1000);
            ConfirmNumError(0.1, 1, 0, 1000);

            ClassicAssert.AreEqual(-36.55589123867069, Finance.IPMT(0.1, 3, 3, 1000), 1e-9);
            ClassicAssert.AreEqual(-18.71, Finance.IPMT(0.1, 3.5, 3, 1000, 0, 0), 0.005);
            ClassicAssert.IsNaN(Finance.IPMT(0.1, 4, 3, 1000));
            ClassicAssert.IsNaN(Finance.IPMT(0.1, 4.9, 3.9, 1000, 0, 0));
        }

        private static void ConfirmNumError(params double[] args)
        {
            ValueEval[] evals = new ValueEval[args.Length];
            for (int i = 0; i < args.Length; i++)
            {
                evals[i] = new NumberEval(args[i]);
            }
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, new IPMT().Evaluate(evals, 0, 0));
        }

        private static void ConfirmApproximately(double expected, params double[] args)
        {
            ValueEval[] evals = new ValueEval[args.Length];
            for (int i = 0; i < args.Length; i++)
            {
                evals[i] = new NumberEval(args[i]);
            }
            ValueEval result = new IPMT().Evaluate(evals, 0, 0);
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
            ValueEval result = new IPMT().Evaluate(evals, 0, 0);
            ClassicAssert.IsInstanceOf<NumberEval>(result);
            ClassicAssert.AreEqual(expected, ((NumberEval)result).NumberValue, 1e-9);
        }
    }

}
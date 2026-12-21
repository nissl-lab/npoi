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
    using NPOI.SS.Formula.Eval;
    using NPOI.SS.Formula.Functions;
    using NPOI.SS.UserModel;
    using NUnit.Framework;
    using NUnit.Framework.Legacy;
    using static NPOI.SS.Formula.Functions.Offset;

    /**
     * Tests for OFFSET function implementation
     *
     * @author Josh Micich
     */
    [TestFixture]
    public class TestOffset
    {

        private static void ConfirmDoubleConvert(double doubleVal, int expected)
        {
            try
            {
                ClassicAssert.AreEqual(expected, Offset.EvaluateIntArg(new NumberEval(doubleVal), -1, -1));
            }
            catch(EvaluationException e)
            {
                throw new AssertionException("Unexpected error '" + e.GetErrorEval().ToString() + "'.");
            }
        }

        /**
         * Excel's double to int conversion (for function 'OFFSET()') behaves more like Math.floor().
         * Note - negative values are not symmetrical
         * Fractional values are silently tRuncated.
         * TRuncation is toward negative infInity.
         */
        [Test]
        public void TestDoubleConversion()
        {

            ConfirmDoubleConvert(100.09, 100);
            ConfirmDoubleConvert(100.01, 100);
            ConfirmDoubleConvert(100.00, 100);
            ConfirmDoubleConvert(99.99, 99);

            ConfirmDoubleConvert(+2.01, +2);
            ConfirmDoubleConvert(+2.00, +2);
            ConfirmDoubleConvert(+1.99, +1);
            ConfirmDoubleConvert(+1.01, +1);
            ConfirmDoubleConvert(+1.00, +1);
            ConfirmDoubleConvert(+0.99, 0);
            ConfirmDoubleConvert(+0.01, 0);
            ConfirmDoubleConvert(0.00, 0);
            ConfirmDoubleConvert(-0.01, -1);
            ConfirmDoubleConvert(-0.99, -1);
            ConfirmDoubleConvert(-1.00, -1);
            ConfirmDoubleConvert(-1.01, -2);
            ConfirmDoubleConvert(-1.99, -2);
            ConfirmDoubleConvert(-2.00, -2);
            ConfirmDoubleConvert(-2.01, -3);
        }

        [Test]
        public void TestLinearOffsetRange()
        {
            Offset.LinearOffsetRange lor;

            lor = new Offset.LinearOffsetRange(3, 2);
            ClassicAssert.AreEqual(3, lor.FirstIndex);
            ClassicAssert.AreEqual(4, lor.LastIndex);
            lor = lor.NormaliseAndTranslate(0); // expected no change
            ClassicAssert.AreEqual(3, lor.FirstIndex);
            ClassicAssert.AreEqual(4, lor.LastIndex);

            lor = lor.NormaliseAndTranslate(5);
            ClassicAssert.AreEqual(8, lor.FirstIndex);
            ClassicAssert.AreEqual(9, lor.LastIndex);

            // negative length

            lor = new Offset.LinearOffsetRange(6, -4).NormaliseAndTranslate(0);
            ClassicAssert.AreEqual(3, lor.FirstIndex);
            ClassicAssert.AreEqual(6, lor.LastIndex);


            // bounds Checking
            lor = new Offset.LinearOffsetRange(0, 100);
            ClassicAssert.IsFalse(lor.IsOutOfBounds(0, 16383));
            lor = lor.NormaliseAndTranslate(16300);
            ClassicAssert.IsTrue(lor.IsOutOfBounds(0, 16383));
            ClassicAssert.IsFalse(lor.IsOutOfBounds(0, 65535));

            // an offset and a length that do not fit an int when they are added
            lor = new LinearOffsetRange(int.MaxValue, 2);
            ClassicAssert.AreEqual(int.MaxValue + 1L, lor.LastIndex);
            ClassicAssert.IsTrue(lor.IsOutOfBounds(0, 1048575));
            ClassicAssert.IsTrue(lor.NormaliseAndTranslate(5).IsOutOfBounds(0, 1048575));
            lor = new LinearOffsetRange(int.MinValue, int.MinValue).NormaliseAndTranslate(0);
            ClassicAssert.IsTrue(lor.IsOutOfBounds(0, 1048575));
        }

        [TestCase("OFFSET(A1,2147483647,0,2,1)")]
        [TestCase("OFFSET(A1,0,2147483647,1,2)")]
        [TestCase("OFFSET(A3,2147483647,0)")]
        [TestCase("OFFSET(C1,0,2147483647)")]
        [TestCase("OFFSET(A1,-2147483648,0,-2147483648,1)")]
        [TestCase("OFFSET(A1,0,-2147483648,1,-2147483648)")]
        [TestCase("OFFSET(A1,0,0,2147483647,1)")]
        [TestCase("OFFSET(A1,0,0,1,2147483647)")]
        public void TestOffsetNearIntLimits(string formula)
        {
            using IWorkbook workbook = new HSSFWorkbook();
            ICell cell = workbook.CreateSheet().CreateRow(0).CreateCell(5);
            cell.SetCellFormula("SUM(" + formula + ")");
            IFormulaEvaluator evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            ClassicAssert.AreEqual(CellType.Error, evaluator.EvaluateFormulaCell(cell));
            ClassicAssert.AreEqual(FormulaError.REF.Code, cell.ErrorCellValue);
        }

        [Test]
        public void TestOffsetWithEmpty23Arguments()
        {
            IWorkbook workbook = new HSSFWorkbook();
            ICell cell = workbook.CreateSheet().CreateRow(0).CreateCell(0);
            cell.SetCellFormula("OFFSET(B1,,)");
            string value = "EXPECTED_VALUE";
            ICell valueCell = cell.Row.CreateCell(1);
            valueCell.SetCellValue(value);
            workbook.GetCreationHelper().CreateFormulaEvaluator().EvaluateAll();
            ClassicAssert.AreEqual(CellType.String, cell.CachedFormulaResultType);
            ClassicAssert.AreEqual(value, cell.StringCellValue);
        }

        /**
        * A negative height or width counts back from the offset cell, which is the last cell of the area
        */
        [TestCase("SUM(OFFSET(A7,0,0,-4,1))", 22)]
        [TestCase("ROWS(OFFSET(A7,0,0,-4,1))", 4)]
        [TestCase("SUM(OFFSET(A3,0,0,-3,1))", 6)]
        [TestCase("SUM(OFFSET(A1,6,0,-1,1))", 7)]
        [TestCase("SUM(OFFSET(A2:A3,4,0,-2,1))", 11)]
        [TestCase("SUM(OFFSET(G1,0,0,1,-4))", 22)]
        [TestCase("COLUMNS(OFFSET(G1,0,0,1,-4))", 4)]
        [TestCase("SUM(OFFSET(C1,0,0,1,-3))", 6)]
        [TestCase("SUM(OFFSET(A4,0,0,4,1))", 22)]
        public void TestOffsetWithNegativeHeightOrWidth(string formula, double expected)
        {
            using IWorkbook workbook = new HSSFWorkbook();
            ISheet sheet = workbook.CreateSheet();
            for(int i = 0; i < 7; i++)
            {
                sheet.CreateRow(i).CreateCell(0).SetCellValue(i + 1);
                sheet.GetRow(0).CreateCell(i).SetCellValue(i + 1);
            }
            ICell cell = sheet.CreateRow(10).CreateCell(10);
            cell.SetCellFormula(formula);
            IFormulaEvaluator evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            ClassicAssert.AreEqual(CellType.Numeric, evaluator.EvaluateFormulaCell(cell));
            ClassicAssert.AreEqual(expected, cell.NumericCellValue, 0);
        }

        [TestCase("OFFSET(A4,0,0,-5,1)")]
        [TestCase("OFFSET(D1,0,0,1,-5)")]
        public void TestOffsetWithNegativeHeightOrWidthOutOfBounds(string formula)
        {
            using IWorkbook workbook = new HSSFWorkbook();
            ICell cell = workbook.CreateSheet().CreateRow(10).CreateCell(10);
            cell.SetCellFormula("SUM(" + formula + ")");
            IFormulaEvaluator evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            ClassicAssert.AreEqual(CellType.Error, evaluator.EvaluateFormulaCell(cell));
            ClassicAssert.AreEqual(FormulaError.REF.Code, cell.ErrorCellValue);
        }

        [Test]
        public void TestTooFewOrTooManyArguments()
        {
            ValueEval refEval = EvalFactory.CreateRefEval("A1");
            ValueEval zero = new NumberEval(0);
            Offset offset = new Offset();
            ClassicAssert.AreEqual(ErrorEval.VALUE_INVALID, offset.Evaluate(new ValueEval[] { }, 0, 0));
            ClassicAssert.AreEqual(ErrorEval.VALUE_INVALID, offset.Evaluate(new ValueEval[] { refEval }, 0, 0));
            ClassicAssert.AreEqual(ErrorEval.VALUE_INVALID, offset.Evaluate(new ValueEval[] { refEval, zero }, 0, 0));
            ClassicAssert.AreEqual(ErrorEval.VALUE_INVALID,
                offset.Evaluate(new ValueEval[] { refEval, zero, zero, zero, zero, zero }, 0, 0));
        }
    }
}
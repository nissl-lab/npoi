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

using NPOI.XSSF.UserModel;

namespace TestCases.SS.Formula.Functions
{
    using NPOI.HSSF.UserModel;
    using NPOI.SS.Formula.Eval;
    using NPOI.SS.Formula.Functions;
    using NPOI.SS.UserModel;
    using NUnit.Framework;using NUnit.Framework.Legacy;
    using System;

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

        [Test]
        public void TestOffsetColumnGreaterThan255XSSF()
        {
            using XSSFWorkbook wb = new XSSFWorkbook();
            ISheet sheet = wb.CreateSheet("Sheet1");
            IFormulaEvaluator evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();

            // Populate row 0 across columns 250..265 (crossing the 255/IV boundary)
            IRow row = sheet.CreateRow(0);
            for(int col = 250; col <= 265; col++)
            {
                row.GetCell(col, MissingCellPolicy.CREATE_NULL_AS_BLANK).SetCellValue(col + 1);
            }

            // Row 2: =OFFSET(A1, 0, col) referencing columns past 255 (IW1, IX1, etc.)
            IRow row1 = sheet.CreateRow(1);
            for(int col = 250; col <= 265; col++)
            {
                ICell formulaCell = row1.CreateCell(col);
                formulaCell.SetCellFormula($"OFFSET(A1, 0, {col})");

                CellValue evaluated = evaluator.Evaluate(formulaCell);
                ClassicAssert.AreEqual(CellType.Numeric, evaluated.CellType);
                ClassicAssert.AreEqual(col + 1, evaluated.NumberValue, 0);
            }

            // Row 3: test row index > 1,048,576, column index 16384 (EXCEL2007 limit)
            ICell deepCell = sheet.CreateRow(1048575).CreateCell(16383);
            deepCell.SetCellValue(999);

            ICell deepFormula = sheet.CreateRow(2).CreateCell(0);
            deepFormula.SetCellFormula("OFFSET(A1, 1048575, 16383)");
            evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();
            ClassicAssert.AreEqual(999, evaluator.Evaluate(deepFormula).NumberValue, 0);

            deepFormula.SetCellFormula("OFFSET(A1, 1048576, 16384)");
            evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();
            ClassicAssert.AreEqual(0, evaluator.Evaluate(deepFormula).NumberValue, 0);
        }

        [Test]
        public void TestOffsetEdgeColumnsHSSF()
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet("Sheet1");
            IFormulaEvaluator evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();

            // Column 255 (IV) is the max valid column in .xls
            IRow row = sheet.CreateRow(16383);
            row.CreateCell(255).SetCellValue(123);

            ICell formulaCell = sheet.CreateRow(1).CreateCell(0);
            formulaCell.SetCellFormula("OFFSET(A1, 16383, 255)");

            CellValue evaluated = evaluator.Evaluate(formulaCell);
            ClassicAssert.AreEqual(CellType.Numeric, evaluated.CellType);
            ClassicAssert.AreEqual(123, evaluated.NumberValue, 0);

            formulaCell.SetCellFormula("OFFSET(A1, 16384, 256)");
            evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();
            evaluated = evaluator.Evaluate(formulaCell);
            ClassicAssert.AreEqual(0, evaluated.NumberValue, 0);
        }
    }
}
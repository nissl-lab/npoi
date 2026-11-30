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
    using NPOI.SS.UserModel;
    using NPOI.XSSF.UserModel;
    using NUnit.Framework;
    using NUnit.Framework.Legacy;

    /**
    * XSSF-specific tests for the {@code OFFSET} function, including row indices above
    * {@link Short#MAX_VALUE} (32,767) (follow-up to Bug #66614).
    */
    [TestFixture]
    public class TestOffset
    {
        [Test]
        public void TestOffsetWithExcel2007Limits()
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

            // test row index = 1,048,575, column index = 16383 (within EXCEL2007 limit)
            ICell deepRowCell = sheet.CreateRow(1048575).CreateCell(16383);
            deepRowCell.SetCellValue(999);
            ICell deepFormula = sheet.CreateRow(2).CreateCell(0);
            deepFormula.SetCellFormula("OFFSET(A1, 1048575, 16383)");
            evaluator.ClearAllCachedResultValues();
            ClassicAssert.AreEqual(999, evaluator.Evaluate(deepFormula).NumberValue, 0);

            // test row index > 1,048,575 (EXCEL2007 limit)
            deepFormula.SetCellFormula("OFFSET(A1, 1048576, 1)");
            evaluator.ClearAllCachedResultValues();
            CellValue result = evaluator.Evaluate(deepFormula);
            ClassicAssert.AreEqual(CellType.Error, result.CellType);

            // test column index > 16383 (EXCEL2007 limit)
            deepFormula.SetCellFormula("OFFSET(A1, 1, 16384)");
            evaluator.ClearAllCachedResultValues();
            result = evaluator.Evaluate(deepFormula);
            ClassicAssert.AreEqual(CellType.Error, result.CellType);
        }

        // beyond the last row only, beyond the last column only, beyond both
        [TestCase("OFFSET(A1, 1048576, 0)")]
        [TestCase("OFFSET(A1, 0, 16384)")]
        [TestCase("OFFSET(A1, 1048576, 16384)")]
        // an area that starts within the sheet and ends beyond it
        [TestCase("OFFSET(A1, 1048575, 0, 2, 1)")]
        [TestCase("OFFSET(A1, 0, 16383, 1, 2)")]
        [TestCase("OFFSET(A1, -1, 0)")]
        [TestCase("OFFSET(A1, 0, -1)")]
        public void TestOffsetOutOfBounds(string formula)
        {
            using XSSFWorkbook wb = new XSSFWorkbook();
            ICell cell = wb.CreateSheet("Sheet1").CreateRow(2).CreateCell(0);
            cell.SetCellFormula(formula);
            CellValue result = wb.GetCreationHelper().CreateFormulaEvaluator().Evaluate(cell);
            ClassicAssert.AreEqual(CellType.Error, result.CellType);
            ClassicAssert.AreEqual(FormulaError.REF.Code, result.ErrorValue);
        }
    }
}
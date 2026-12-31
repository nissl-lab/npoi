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

    [TestFixture]
    public class TestValue
    {
        [Test]
        public void TestValueOnEmptyCell()
        {
            using XSSFWorkbook wb = new XSSFWorkbook();
            ISheet sheet = wb.CreateSheet("Sheet1");
            IFormulaEvaluator evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();

            //A1 is empty
            IRow row1 = sheet.CreateRow(0);
            ICell c1 = row1.CreateCell(2);
            c1.SetCellFormula("VALUE(A1)");
            evaluator.EvaluateAll();
            ClassicAssert.AreEqual(0d, c1.NumericCellValue);

            //A2 is empty
            IRow row2 = sheet.CreateRow(1);
            ICell b2 = row2.CreateCell(1);
            b2.SetCellFormula("A2");

            ICell c2 = row2.CreateCell(2);
            c2.SetCellFormula("VALUE(B2)");
            evaluator.EvaluateAll();
            ClassicAssert.AreEqual(0d, c2.NumericCellValue);
        }

        private static readonly object[] ValueTextTestCases =
        {
            new object[] { "VALUE(\"\")", CellType.Error, (double)FormulaError.VALUE.Code },
            new object[] { "VALUE(\" \")", CellType.Error, (double)FormulaError.VALUE.Code },
            new object[] { "VALUE(\"abc\")", CellType.Error, (double)FormulaError.VALUE.Code },
            new object[] { "VALUE(\"0\")", CellType.Numeric, 0d }
        };

        [TestCaseSource(nameof(ValueTextTestCases))]
        public void TestValueWithTextInputs(string formula, CellType expectedType, double expectedValue)
        {
            using XSSFWorkbook wb = new XSSFWorkbook();
            ISheet sheet = wb.CreateSheet("Sheet1");
            IFormulaEvaluator evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();

            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);
            cell.SetCellFormula(formula);
            evaluator.EvaluateFormulaCell(cell);

            ClassicAssert.AreEqual(expectedType, cell.CachedFormulaResultType);
            if(expectedType == CellType.Error)
            {
                ClassicAssert.AreEqual((byte) expectedValue, cell.ErrorCellValue);
            }
            else
            {
                ClassicAssert.AreEqual(expectedValue, cell.NumericCellValue);
            }
        }
    }
}

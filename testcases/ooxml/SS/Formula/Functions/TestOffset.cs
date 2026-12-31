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
    using NPOI.SS.UserModel;
    using NPOI.XSSF.UserModel;
    using NUnit.Framework;
    using NUnit.Framework.Legacy;
    using TestCases.HSSF;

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

        [TestCase("SUM(OFFSET(A1,0,255))", 7)]
        [TestCase("SUM(OFFSET(A1,65535,0))", 9)]
        [TestCase("SUM(OFFSET(A2,0,0,65535,256))", 9)]
        [TestCase("COLUMNS(OFFSET(A1,0,0,1,256))", 256)]
        [TestCase("ROWS(OFFSET(A1,0,0,65536,1))", 65536)]
        public void TestOffsetAtExcel97Limits(string formula, double expected)
        {
            using IWorkbook workbook = new HSSFWorkbook();
            ISheet sheet = workbook.CreateSheet();
            IRow row = sheet.CreateRow(0);
            row.CreateCell(0).SetCellValue(5);
            row.CreateCell(255).SetCellValue(7);
            sheet.CreateRow(65535).CreateCell(0).SetCellValue(9);
            ICell cell = row.CreateCell(5);
            cell.SetCellFormula(formula);

            IFormulaEvaluator evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            ClassicAssert.AreEqual(CellType.Numeric, evaluator.EvaluateFormulaCell(cell));
            ClassicAssert.AreEqual(expected, cell.NumericCellValue, 0);
        }

        [TestCase("OFFSET(A1,0,256)")]
        [TestCase("OFFSET(IV1,0,1)")]
        [TestCase("OFFSET(A1,0,0,1,257)")]
        [TestCase("OFFSET(A1,65536,0)")]
        [TestCase("OFFSET(A65536,1,0)")]
        [TestCase("OFFSET(A1,0,0,65537,1)")]
        public void TestOffsetBeyondExcel97Limits(string formula)
        {
            using IWorkbook workbook = new HSSFWorkbook();
            IRow row = workbook.CreateSheet().CreateRow(0);
            row.CreateCell(0).SetCellValue(5);
            ICell cell = row.CreateCell(5);
            cell.SetCellFormula("SUM(" + formula + ")");

            IFormulaEvaluator evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            ClassicAssert.AreEqual(CellType.Error, evaluator.EvaluateFormulaCell(cell));
            ClassicAssert.AreEqual(FormulaError.REF.Code, cell.ErrorCellValue);
        }

        [Test]
        public void TestOffsetCrossWorkbookLimits()
        {
            using HSSFWorkbook wbXls = HSSFTestDataSamples.OpenSampleWorkbook("poi66614.xls");
            using XSSFWorkbook wbXlsx = new XSSFWorkbook(HSSFTestDataSamples.OpenSampleFileStream("poi66614.xlsx"));

            IFormulaEvaluator evalXls = new HSSFFormulaEvaluator(wbXls);
            IFormulaEvaluator evalXlsx = new XSSFFormulaEvaluator(wbXlsx);

            BaseFormulaEvaluator.SetupEnvironment(
                new string[] { "poi66614.xls", "poi66614.xlsx" },
                new BaseFormulaEvaluator[] { (BaseFormulaEvaluator) evalXls, (BaseFormulaEvaluator) evalXlsx }
            );

            // 1. HOST: .xls (256-column limit, max offset 255 from A1)
            ISheet xlsSheet = wbXls.GetSheetAt(0);
            evalXls.EvaluateAll();

            // Pre-existing formulas saved in poi66614.xls
            ICell xlsExistingC1 = xlsSheet.GetRow(0).GetCell(2); // OFFSET([poi66614.xlsx]Sheet1!$A$1,0,255) -> valid (col IV = 256th col)
            ICell xlsExistingC2 = xlsSheet.GetRow(1).GetCell(2); // OFFSET([poi66614.xlsx]Sheet1!$A$1,0,256) -> #REF! (exceeds host .xls 256-col limit)
            ICell xlsExistingD1 = xlsSheet.GetRow(0).GetCell(3); // OFFSET(A1,0,256) -> #REF! (same-workbook check past col IV)

            ClassicAssert.AreEqual(CellType.Formula, xlsExistingC1.CellType);
            ClassicAssert.AreEqual(255, xlsExistingC1.NumericCellValue);

            CellValue xlsValC2 = evalXls.Evaluate(xlsExistingC2);
            ClassicAssert.AreEqual(CellType.Error, xlsValC2.CellType);
            ClassicAssert.AreEqual(FormulaError.REF.Code, xlsValC2.ErrorValue);

            CellValue xlsValD1 = evalXls.Evaluate(xlsExistingD1);
            ClassicAssert.AreEqual(CellType.Error, xlsValD1.CellType);
            ClassicAssert.AreEqual(FormulaError.REF.Code, xlsValD1.ErrorValue);

            // Dynamically created formulas in .xls (verifies formula parser + evaluator)
            ICell xlsDynamicE1 = xlsSheet.GetRow(0).CreateCell(4);
            ICell xlsDynamicE2 = xlsSheet.GetRow(1).CreateCell(4);
            ICell xlsDynamicF1 = xlsSheet.GetRow(0).CreateCell(5);
            xlsDynamicE1.SetCellFormula("OFFSET([poi66614.xlsx]Sheet1!$A$1,0,255)"); // Valid: last column allowed by host .xls
            xlsDynamicE2.SetCellFormula("OFFSET([poi66614.xlsx]Sheet1!$A$1,0,256)"); // #REF!: blocked by host .xls limit even though .xlsx has col 257
            xlsDynamicF1.SetCellFormula("OFFSET(A1,0,256)");                       // #REF!: blocked by host .xls limit

            evalXls.ClearAllCachedResultValues();
            evalXls.EvaluateAll();

            ClassicAssert.AreEqual(CellType.Formula, xlsDynamicE1.CellType);
            ClassicAssert.AreEqual(255, xlsDynamicE1.NumericCellValue);

            CellValue xlsValE2 = evalXls.Evaluate(xlsDynamicE2);
            ClassicAssert.AreEqual(CellType.Error, xlsValE2.CellType);
            ClassicAssert.AreEqual(FormulaError.REF.Code, xlsValE2.ErrorValue);

            CellValue xlsValF1 = evalXls.Evaluate(xlsDynamicF1);
            ClassicAssert.AreEqual(CellType.Error, xlsValF1.CellType);
            ClassicAssert.AreEqual(FormulaError.REF.Code, xlsValF1.ErrorValue);

            // 2. HOST: .xlsx (16,384-column limit, max offset 16,383 from A1)
            ISheet xlsxSheet = wbXlsx.GetSheetAt(0);
            evalXlsx.EvaluateAll();

            // Pre-existing formulas saved in poi66614.xlsx
            ICell xlsxExistingC1 = xlsxSheet.GetRow(0).GetCell(2); // OFFSET([poi66614.xls]Sheet1!$A$1,0,256) -> 0 (allowed by host .xlsx; not existing cell in .xls evaluates to 0)
            ICell xlsxExistingC2 = xlsxSheet.GetRow(1).GetCell(2); // OFFSET([poi66614.xls]Sheet1!$A$1,0,255) -> 255 (within .xls bounds)
            ICell xlsxExistingD1 = xlsxSheet.GetRow(0).GetCell(3); // OFFSET(A1,0,256) -> 256 (same-workbook check within .xlsx bounds)

            ClassicAssert.AreEqual(CellType.Formula, xlsxExistingC1.CellType);
            ClassicAssert.AreEqual(0, xlsxExistingC1.NumericCellValue);

            ClassicAssert.AreEqual(CellType.Formula, xlsxExistingC2.CellType);
            ClassicAssert.AreEqual(255, xlsxExistingC2.NumericCellValue);

            ClassicAssert.AreEqual(CellType.Formula, xlsxExistingD1.CellType);
            ClassicAssert.AreEqual(256, xlsxExistingD1.NumericCellValue);

            // Dynamically created formulas in .xlsx (verifies formula parser + evaluator)
            ICell xlsxDynamicE1 = xlsxSheet.GetRow(0).CreateCell(4);
            ICell xlsxDynamicE2 = xlsxSheet.GetRow(1).CreateCell(4);
            ICell xlsxDynamicF1 = xlsxSheet.GetRow(0).CreateCell(5);
            xlsxDynamicE1.SetCellFormula("OFFSET([poi66614.xls]Sheet1!$A$1,0,256)"); // 0: host .xlsx permits offset 256; not existing cell in target .xls defaults to 0
            xlsxDynamicE2.SetCellFormula("OFFSET([poi66614.xls]Sheet1!$A$1,0,255)"); // 255: reads last column (IV1) of target .xls
            xlsxDynamicF1.SetCellFormula("OFFSET(A1,0,256)");                       // 256: valid within host .xlsx

            evalXlsx.ClearAllCachedResultValues();
            evalXlsx.EvaluateAll();

            ClassicAssert.AreEqual(CellType.Formula, xlsxDynamicE1.CellType);
            ClassicAssert.AreEqual(0, xlsxDynamicE1.NumericCellValue);

            ClassicAssert.AreEqual(CellType.Formula, xlsxDynamicE2.CellType);
            ClassicAssert.AreEqual(255, xlsxDynamicE2.NumericCellValue);

            ClassicAssert.AreEqual(CellType.Formula, xlsxDynamicF1.CellType);
            ClassicAssert.AreEqual(256, xlsxDynamicF1.NumericCellValue);
        }
    }
}
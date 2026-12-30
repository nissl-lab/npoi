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
    using NPOI.SS.Formula.Eval;
    using NPOI.SS.Formula.Functions;
    using NPOI.SS.UserModel;
    using NPOI.SS.Util;
    using NPOI.Util;
    using NPOI.XSSF;
    using NUnit.Framework;using NUnit.Framework.Legacy;
    using TestCases.HSSF;

    [TestFixture]
    public class TestCountifs
    {
        private IWorkbook workbook;

        [SetUp]
        public void Setup()
        {
            // not sure why we allow this, COUNTIFS() is only available
            // in OOXML, it was introduced with Office 2007
            workbook = new HSSFWorkbook();
        }

        [TearDown]
        public void Teardown()
        {
            IOUtils.CloseQuietly(workbook);
        }

        [Test]
        public void TestCallFunction()
        {
            ISheet sheet = workbook.CreateSheet("test");
            IRow row1 = sheet.CreateRow(0);
            ICell cellA1 = row1.CreateCell(0, CellType.Formula);
            ICell cellB1 = row1.CreateCell(1, CellType.Numeric);
            ICell cellC1 = row1.CreateCell(2, CellType.Numeric);
            ICell cellD1 = row1.CreateCell(3, CellType.Numeric);
            ICell cellE1 = row1.CreateCell(4, CellType.Numeric);
            cellB1.SetCellValue(1);
            cellC1.SetCellValue(1);
            cellD1.SetCellValue(2);
            cellE1.SetCellValue(4);

            cellA1.SetCellFormula("COUNTIFS(B1:C1,1, D1:E1,2)");
            IFormulaEvaluator Evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            CellValue Evaluate = Evaluator.Evaluate(cellA1);
            ClassicAssert.AreEqual(1.0d, Evaluate.NumberValue, 0.000000000000001);
        }

        // issue#825
        [Test]
        public void TestMultiRows()
        {
            ISheet sheet = workbook.CreateSheet("test");
            IRow row1 = sheet.CreateRow(0);
            IRow row2 = sheet.CreateRow(1);
            IRow row3 = sheet.CreateRow(2);

            ICell cellA1 = row1.CreateCell(0, CellType.Formula);

            ICell cellB1 = row2.CreateCell(1, CellType.Numeric);
            ICell cellC1 = row1.CreateCell(2, CellType.Numeric);
            ICell cellB2 = row2.CreateCell(1, CellType.Numeric);
            ICell cellC2 = row2.CreateCell(2, CellType.Numeric);
            ICell cellB3 = row3.CreateCell(1, CellType.Numeric);
            ICell cellC3 = row3.CreateCell(2, CellType.Numeric);


            cellB1.SetCellValue(1);
            cellB2.SetCellValue(2);
            cellB3.SetCellValue(2);

            cellC1.SetCellValue(2);
            cellC2.SetCellValue(2);
            cellC3.SetCellValue(3);

            // Only Row2 satisfy both conditions, so result should be 1
            cellA1.SetCellFormula("COUNTIFS(B1:B3,2, C1:C3,2)");
            IFormulaEvaluator Evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            CellValue Evaluate = Evaluator.Evaluate(cellA1);
            ClassicAssert.AreEqual(1.0d, Evaluate.NumberValue);
        }

        [Test]
        public void TestCallFunction_invalidArgs()
        {
            HSSFWorkbook workbook = new HSSFWorkbook();
            ISheet sheet = workbook.CreateSheet("test");
            IRow row1 = sheet.CreateRow(0);
            ICell cellA1 = row1.CreateCell(0, CellType.Formula);
            cellA1.CellFormula = (/*setter*/"COUNTIFS()");
            IFormulaEvaluator Evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            CellValue Evaluate = Evaluator.Evaluate(cellA1);
            ClassicAssert.AreEqual(15, Evaluate.ErrorValue);
            cellA1.CellFormula = (/*setter*/"COUNTIFS(A1:C1)");
            Evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            Evaluate = Evaluator.Evaluate(cellA1);
            ClassicAssert.AreEqual(15, Evaluate.ErrorValue);
            cellA1.SetCellFormula("COUNTIFS(A1:C1,2,2)");
            Evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            Evaluate = Evaluator.Evaluate(cellA1);
            ClassicAssert.AreEqual(15, Evaluate.ErrorValue);
        }

        [Test]
        public void TestBug56822()
        {
            workbook = XSSFTestDataSamples.OpenSampleWorkbook("56822-Countifs.xlsx");
            IFormulaEvaluator evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            ICell cell = SheetUtil.GetCell(workbook.GetSheetAt(0), 0, 3);
            ClassicAssert.IsNotNull(cell, "Test workbook missing cell D1");
            CellValue evaluate = evaluator.Evaluate(cell);
            ClassicAssert.AreEqual(2.0d, evaluate.NumberValue, 0.00000000000001);
        }

        // A1:E1 = foo, foo, bar, baz, bar and A2:E2 = 1, 2, 3, 4, 5
        private ISheet CreateSheetForArrayCriteria()
        {
            ISheet sheet = workbook.CreateSheet("test");
            IRow row1 = sheet.CreateRow(0);
            IRow row2 = sheet.CreateRow(1);
            string[] texts = { "foo", "foo", "bar", "baz", "bar" };
            for(int i = 0; i < texts.Length; i++)
            {
                row1.CreateCell(i).SetCellValue(texts[i]);
                row2.CreateCell(i).SetCellValue(i + 1);
            }
            return sheet;
        }

        private void AssertFormula(ISheet sheet, int rowIndex, int columnIndex, string formula, double expected)
        {
            IRow row = sheet.GetRow(rowIndex) ?? sheet.CreateRow(rowIndex);
            ICell cell = row.CreateCell(columnIndex);
            cell.SetCellFormula(formula);
            AssertNumeric(cell, formula, expected);
        }

        private void AssertNumeric(ICell cell, string formula, double expected)
        {
            CellValue value = workbook.GetCreationHelper().CreateFormulaEvaluator().Evaluate(cell);
            string message = formula + " in " + cell.Address;
            Assert.That(value.CellType, Is.EqualTo(CellType.Numeric), message + " gave error code " + value.ErrorValue);
            Assert.That(value.NumberValue, Is.EqualTo(expected), message);
        }

        /// <summary>
        /// Bug 70005 - SUM(COUNTIFS) with an array of criteria used only one of them, picked by the position
        /// of the formula cell, and gave #VALUE! when that position is outside the array.
        /// </summary>
        [TestCase(0)]
        [TestCase(3)]
        public void TestBug70005(int columnIndex)
        {
            ISheet sheet = CreateSheetForArrayCriteria();

            AssertFormula(sheet, 2, columnIndex, "SUM(COUNTIFS(A1:F1,{\"bar\",\"baz\"}))", 3);
            AssertFormula(sheet, 3, columnIndex, "SUM(COUNTIFS(A1:F1,{\"bar\";\"foo\"}))", 4);
            AssertFormula(sheet, 4, columnIndex, "SUM(COUNTIFS(A1:F1,{\"bar\",\"baz\"},A2:F2,\">3\"))", 2);
        }

        [Test]
        public void TestArrayCriteriaGiveOneResultForEachElement()
        {
            ISheet sheet = CreateSheetForArrayCriteria();

            AssertFormula(sheet, 2, 3, "MAX(COUNTIFS(A1:F1,{\"baz\",\"bar\"}))", 2);
            AssertFormula(sheet, 3, 3, "SUMPRODUCT(COUNTIFS(A1:F1,{\"bar\",\"baz\"}),{10,1})", 21);
            // outside of an array formula a cell shows the first element
            AssertFormula(sheet, 4, 3, "COUNTIFS(A1:F1,{\"baz\",\"bar\"})", 1);
        }

        [Test]
        public void TestTwoArrayCriteria()
        {
            ISheet sheet = CreateSheetForArrayCriteria();

            // two rows are matched element by element: bar and >3, foo and >1
            AssertFormula(sheet, 2, 3, "SUM(COUNTIFS(A1:F1,{\"bar\",\"foo\"},A2:F2,{\">3\",\">1\"}))", 2);
            // a row and a column give every combination: bar and >3, foo and >3, bar and >1, foo and >1
            AssertFormula(sheet, 3, 3, "SUM(COUNTIFS(A1:F1,{\"bar\",\"foo\"},A2:F2,{\">3\";\">1\"}))", 4);
        }

        [Test]
        public void TestArrayCriteriaInSumifsMaxifsMinifs()
        {
            ISheet sheet = CreateSheetForArrayCriteria();

            AssertFormula(sheet, 2, 3, "SUM(SUMIFS(A2:F2,A1:F1,{\"bar\",\"foo\"}))", 11);
            AssertFormula(sheet, 3, 3, "MAX(MAXIFS(A2:F2,A1:F1,{\"baz\",\"foo\"}))", 4);
            AssertFormula(sheet, 4, 3, "MIN(MINIFS(A2:F2,A1:F1,{\"baz\",\"bar\"}))", 3);
        }

        [Test]
        public void TestErrorInArrayCriteria()
        {
            ISheet sheet = CreateSheetForArrayCriteria();
            ICell cell = sheet.CreateRow(2).CreateCell(3);
            cell.SetCellFormula("SUM(COUNTIFS(A1:F1,{\"bar\",#N/A}))");

            CellValue value = workbook.GetCreationHelper().CreateFormulaEvaluator().Evaluate(cell);
            Assert.That(value.CellType, Is.EqualTo(CellType.Error));
            Assert.That(value.ErrorValue, Is.EqualTo(FormulaError.NA.Code));
        }

        [Test]
        public void TestArrayCriteriaInArrayFormula()
        {
            ISheet sheet = CreateSheetForArrayCriteria();
            string formula = "COUNTIFS(A1:F1,{\"bar\",\"baz\",\"foo\"})";
            ICell[] cells = sheet.SetArrayFormula(formula, CellRangeAddress.ValueOf("H4:J4")).FlattenedCells;

            AssertNumeric(cells[0], formula, 2);
            AssertNumeric(cells[1], formula, 1);
            AssertNumeric(cells[2], formula, 2);
        }

        [Test]
        public void TestRangeCriteriaUseCellInSameColumn()
        {
            ISheet sheet = CreateSheetForArrayCriteria();

            AssertFormula(sheet, 2, 0, "COUNTIFS(A1:F1,A1:F1)", 2);
            AssertFormula(sheet, 2, 3, "SUM(COUNTIFS(A1:F1,A1:F1))", 1);
        }

        /// <summary>
        /// The first two arrays are both a row, so the third result has no criterion for A1:F1
        /// </summary>
        [Test]
        public void TestArrayCriteriaOfDifferentLength()
        {
            ISheet sheet = CreateSheetForArrayCriteria();
            string formula = "COUNTIFS(A1:F1,{\"foo\",\"bar\"},A2:F2,{1,\">3\",3})";
            ICell[] cells = sheet.SetArrayFormula(formula, CellRangeAddress.ValueOf("H4:J4")).FlattenedCells;

            AssertNumeric(cells[0], formula, 1);
            AssertNumeric(cells[1], formula, 1);
            AssertNotAvailable(cells[2]);

            // the first array is a single row, which is used for both rows, but it still has no third column
            formula = "COUNTIFS(A1:F1,{\"foo\",\"bar\"},A2:F2,{1,2,3;\">1\",\">3\",4})";
            cells = sheet.SetArrayFormula(formula, CellRangeAddress.ValueOf("H6:J7")).FlattenedCells;

            AssertNumeric(cells[0], formula, 1);
            AssertNumeric(cells[1], formula, 0);
            AssertNotAvailable(cells[2]);
            AssertNumeric(cells[3], formula, 1);
            AssertNumeric(cells[4], formula, 1);
            AssertNotAvailable(cells[5]);
        }

        private void AssertNotAvailable(ICell cell)
        {
            CellValue value = workbook.GetCreationHelper().CreateFormulaEvaluator().Evaluate(cell);
            Assert.That(value.CellType, Is.EqualTo(CellType.Error), cell.Address.ToString());
            Assert.That(value.ErrorValue, Is.EqualTo(FormulaError.NA.Code), cell.Address.ToString());
        }

        /// <summary>
        /// A small column and a small row of criteria can give a huge number of results. The limit is 1048576,
        /// the number of rows in a sheet. As an int the number of results is negative in the last case but one
        /// and 65536 in the last one.
        /// </summary>
        [TestCase(1025, 1024)]
        [TestCase(10000, 10000)]
        [TestCase(65536, 32768)]
        [TestCase(65536, 65537)]
        public void TestTooManyResultsOfArrayCriteria(int height, int width)
        {
            AreaEval range = new CacheAreaEval(0, 0, 0, 0, new ValueEval[] { new NumberEval(1) });
            ValueEval column = new CacheAreaEval(0, 0, height - 1, 0, new ValueEval[height]);
            ValueEval row = new CacheAreaEval(0, 0, 0, width - 1, new ValueEval[width]);
            OperationEvaluationContext ec = new OperationEvaluationContext(null, null, 0, 0, 0, null);

            ValueEval result = Countifs.instance.Evaluate(new ValueEval[] { range, column, range, row }, ec);

            Assert.That(result, Is.EqualTo(ErrorEval.VALUE_INVALID));
        }
    }

}
namespace TestCases.SS.Formula.Functions
{
    using NPOI.HSSF.UserModel;
    using NPOI.SS.Formula.Eval;
    using NPOI.SS.UserModel;
    using NUnit.Framework;
    using NUnit.Framework.Legacy;

    [TestFixture]
    public class TestFactDouble
    {
        private static CellValue Evaluate(string formula)
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet("Sheet1").CreateRow(0).CreateCell(0);
            cell.SetCellFormula(formula);
            return wb.GetCreationHelper().CreateFormulaEvaluator().Evaluate(cell);
        }

        // expected values are what Excel returns
        [TestCase("FACTDOUBLE(10)", 3840d)]
        [TestCase("FACTDOUBLE(21)", 13749310575d)]
        [TestCase("FACTDOUBLE(59)", 2.9215606371473157E+40)]
        [TestCase("FACTDOUBLE(60)", 2.8481308951595837E+41)]
        [TestCase("FACTDOUBLE(255)", 6.5372561564451652E+252)]
        [TestCase("FACTDOUBLE(300)", 8.1544140693805985E+307)]
        [TestCase("FACTDOUBLE(300.5)", 8.1544140693805985E+307)]
        public void TestResultsBeyondLongRange(string formula, double expected)
        {
            CellValue result = Evaluate(formula);
            ClassicAssert.AreEqual(CellType.Numeric, result.CellType);
            ClassicAssert.AreEqual(expected, result.NumberValue);
        }

        [TestCase("FACTDOUBLE(301)")]
        [TestCase("FACTDOUBLE(1000)")]
        [TestCase("FACTDOUBLE(45000)")]
        [TestCase("FACTDOUBLE(1E+20)")]
        public void TestResultTooLargeForDouble(string formula)
        {
            CellValue result = Evaluate(formula);
            ClassicAssert.AreEqual(CellType.Error, result.CellType);
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR.ErrorCode, result.ErrorValue);
        }
    }
}

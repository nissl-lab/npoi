using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NUnit.Framework;
using NUnit.Framework.Legacy;

namespace TestCases.SS.Formula.Functions
{
    [TestFixture]
    public class TestOutOfRangeArguments
    {
        [TestCase("DATEVALUE(\"2023-02-29\")", "#VALUE!")]
        [TestCase("DATEVALUE(\"2023-13-01\")", "#VALUE!")]
        [TestCase("DATEVALUE(\"2023-999999999999-01\")", "#VALUE!")]
        [TestCase("DATE(10000,1,1)", "#NUM!")]
        [TestCase("DATE(9999,13,1)", "#NUM!")]
        [TestCase("REPT(\"X\",-1)", "#VALUE!")]
        [TestCase("REPT(\"X\",1E+10)", "#VALUE!")]
        [TestCase("REPT(\"X\",32768)", "#VALUE!")]
        public void ReturnsErrorValueInsteadOfThrowing(string formula, string expected)
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            cell.SetCellFormula(formula);

            CellValue value = wb.GetCreationHelper().CreateFormulaEvaluator().Evaluate(cell);

            ClassicAssert.AreEqual(CellType.Error, value.CellType);
            ClassicAssert.AreEqual(expected, FormulaError.ForInt(value.ErrorValue).String);
        }

        [TestCase("IFERROR(DATEVALUE(\"2023-999999999999-01\"),0)", 0)]
        [TestCase("LEN(REPT(\"\",2147483647))", 0)]
        [TestCase("LEN(REPT(\"X\",32767))", 32767)]
        public void ReturnsNumberForEdgeArguments(string formula, double expected)
        {
            using HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            cell.SetCellFormula(formula);

            CellValue value = wb.GetCreationHelper().CreateFormulaEvaluator().Evaluate(cell);

            ClassicAssert.AreEqual(CellType.Numeric, value.CellType);
            ClassicAssert.AreEqual(expected, value.NumberValue);
        }
    }
}

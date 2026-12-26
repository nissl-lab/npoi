using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NUnit.Framework;

namespace TestCases.SS.Formula.Functions
{
    /// <summary>
    /// Tests for ROMAN. The expected results are the ones of Excel.
    /// </summary>
    [TestFixture]
    public class TestRoman
    {
        [TestCase("ROMAN(499)", "CDXCIX")]
        [TestCase("ROMAN(499,)", "CDXCIX")]
        [TestCase("ROMAN(499,A1)", "CDXCIX")]
        [TestCase("ROMAN(499,0)", "CDXCIX")]
        [TestCase("ROMAN(499,1)", "LDVLIV")]
        [TestCase("ROMAN(499,4)", "ID")]
        [TestCase("ROMAN(499,TRUE)", "CDXCIX")]
        [TestCase("ROMAN(499,FALSE)", "ID")]
        [TestCase("ROMAN(\"12\")", "XII")]
        [TestCase("ROMAN(0)", "")]
        [TestCase("ROMAN(,)", "")]
        [TestCase("ROMAN(,1)", "")]
        [TestCase("ROMAN(1.9)", "I")]
        [TestCase("ROMAN(499,1.9)", "LDVLIV")]
        [TestCase("ROMAN(499,4.9)", "ID")]
        [TestCase("ROMAN(3999.9)", "MMMCMXCIX")]
        [TestCase("ROMAN(-0.5)", "")]
        [TestCase("ROMAN(499,-0.5)", "CDXCIX")]
        public void TestValue(string formula, string expected)
        {
            using(HSSFWorkbook wb = new HSSFWorkbook())
            {
                HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
                ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(1);
                Util.Utils.AssertString(fe, cell, formula, expected);
            }
        }

        [TestCase("ROMAN(-1)", "#VALUE!")]
        [TestCase("ROMAN(4000)", "#VALUE!")]
        [TestCase("ROMAN(5,5)", "#VALUE!")]
        [TestCase("ROMAN(\"a\")", "#VALUE!")]
        [TestCase("ROMAN(5,\"a\")", "#VALUE!")]
        [TestCase("ROMAN(NA())", "#N/A")]
        [TestCase("ROMAN(5,NA())", "#N/A")]
        [TestCase("ROMAN(0,NA())", "#N/A")]
        [TestCase("ROMAN(0,5)", "#VALUE!")]
        [TestCase("ROMAN(4000,NA())", "#N/A")]
        [TestCase("ROMAN(-1,NA())", "#N/A")]
        [TestCase("ROMAN(,5)", "#VALUE!")]
        [TestCase("ROMAN(,NA())", "#N/A")]
        [TestCase("ROMAN(-1.5)", "#VALUE!")]
        [TestCase("ROMAN(499,-1.5)", "#VALUE!")]
        [TestCase("ROMAN(1E+10)", "#VALUE!")]
        [TestCase("ROMAN(499,1E+10)", "#VALUE!")]
        public void TestError(string formula, string expected)
        {
            using(HSSFWorkbook wb = new HSSFWorkbook())
            {
                HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
                ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(1);
                Util.Utils.AssertError(fe, cell, formula, FormulaError.ForString(expected));
            }
        }
    }
}

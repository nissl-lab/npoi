using System.Globalization;
using NPOI.HSSF.UserModel;
using NPOI.SS.Formula.Eval;
using NPOI.SS.Formula.Functions;
using NPOI.SS.UserModel;
using NUnit.Framework;
using TestCases.SS.Formula.Eval;
using TestCases.SS.Formula.Functions;

namespace TestCases.SS.Formula
{
    /// <summary>
    /// The evaluator mimics Excel's 15-digit arithmetic by converting through <c>decimal</c>, and rounds to a number of
    /// places with <c>Math.Round(double, digits)</c>. Each expected value is what it returned on .NET 10, compared exactly;
    /// with the runtime's own casts and rounding .NET 11 returns the value in the comment instead.
    /// </summary>
    [TestFixture]
    public class TestNet10DecimalArithmetic
    {
        [Test]
        public void MathXRound_AtAMidpointBelowItsDoubleValue_RoundsAwayFromZero()
        {
            // .NET 11 cast: 0.362
            Assert.That(MathX.Round(0.15 + 0.85 * 0.25, 3), Is.EqualTo(0.363));
        }

        [Test]
        public void AddEval_PointOnePlusPointTwo_IsPointThree()
        {
            // .NET 11 cast: 0.30000000000000004
            double result = NumericFunctionInvoker.Invoke(EvalInstances.Add, new ValueEval[] { new NumberEval(0.1), new NumberEval(0.2) }, 0, 0);
            Assert.That(result, Is.EqualTo(0.3));
        }

        [TestCase("0.1+0.2", 0.3)] // .NET 11 cast: 0.30000000000000004
        [TestCase("3587.55+1.251", 3588.801)] // 3588.8010000000004
        [TestCase("0.067*1.032", 0.069144)] // 0.06914400000000001
        [TestCase("0.44152083547856696-1.01", -0.568479164521433)] // -0.5684791645214331
        [TestCase("-1.037489392812126E-06/1.41", -7.358080800086029E-07)] // -7.358080800086E-07
        [TestCase("ROUND(0.15+0.85*0.25,3)", 0.363)] // 0.362
        [TestCase("ROUND(0.15+0.85*76.85,3)", 65.473)] // 65.472
        [TestCase("ROUND(-188985745277.71478,2)", -188985745277.72)] // -188985745277.71
        [TestCase("ROUNDUP(4901987747243.601,2)", 4901987747243.6)] // 4901987747243.61
        [TestCase("INT(4.64*100)/100", 4.64)] // 4.63
        public void Formula_EvaluatesAsOnNet10(string formula, double expected)
        {
            Assert.That(Evaluate(formula).NumberValue, Is.EqualTo(expected));
        }

        [TestCase("FIXED(-188985745277.71478,2)", "-188,985,745,277.72")] // -188,985,745,277.71
        [TestCase("FIXED(-304678419979605.1,-1)", "-304,678,419,979,600")] // -304,678,419,979,610
        public void Fixed_EvaluatesAsOnNet10(string formula, string expected)
        {
            Assert.That(Evaluate(formula).StringValue, Is.EqualTo(expected));
        }

        [TestCase("PERCENTRANK({1,2,3,4,5,6,7,8,9},7.65,4)", 0.8312)] // .NET 11 Math.Round: 0.8313
        public void PercentRank_Interpolated_RoundsAsOnNet10(string formula, double expected)
        {
            Assert.That(Evaluate(formula).NumberValue, Is.EqualTo(expected));
        }

        [TestCase(31563.824685, "31563.82469")] // .NET 11 Math.Round: 31563.82468
        public void GeneralFormat_RoundsAsOnNet10(double value, string expected)
        {
            var formatter = new DataFormatter(CultureInfo.InvariantCulture);
            Assert.That(formatter.FormatRawCellContents(value, 0, "General"), Is.EqualTo(expected));
        }

        [TestCase("1E+29+1", 1e29)]
        [TestCase("7E+28+7E+28", 1.4e29)]
        [TestCase("1E+29-1", 1e29)]
        [TestCase("1E+30/2", 5e29)]
        [TestCase("1E+29*2", 2e29)]
        [TestCase("1E-30*1E+5", 1e-25)]
        [TestCase("1E-20/1E+10", 1e-30)]
        [TestCase("1/1E-30", 1e30)]
        [TestCase("INT((1/3)*3)", 1)]
        [TestCase("ROUNDDOWN(4.8-4,2)", 0.8)]
        [TestCase("IFERROR(1E+300*1E+300,42)", 42)]
        [TestCase("IFERROR(1/0,42)", 42)]
        public void Formula_HandlesValuesBeyondDecimalRangeOrPrecision(string formula, double expected)
        {
            CellValue result = Evaluate(formula);
            Assert.That(result.CellType, Is.EqualTo(CellType.Numeric));
            Assert.That(result.NumberValue, Is.EqualTo(expected).Within(1e-12).Percent);
        }

        private static CellValue Evaluate(string formula)
        {
            using var workbook = new HSSFWorkbook();
            ICell cell = workbook.CreateSheet().CreateRow(0).CreateCell(0);
            cell.SetCellFormula(formula);
            return workbook.GetCreationHelper().CreateFormulaEvaluator().Evaluate(cell);
        }
    }
}

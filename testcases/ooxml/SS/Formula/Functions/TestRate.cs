using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NUnit.Framework;using NUnit.Framework.Legacy;
using System.Globalization;
using TestCases.SS.Util;

namespace TestCases.SS.Formula.Functions
{
    /// <summary>
    /// Testing Rate
    /// </summary>
    [TestFixture]
    public class TestRate
    {
        private IWorkbook _workbook;
        private IFormulaEvaluator _formulaEvaluator;
        private ISheet _sheet;

        [OneTimeSetUp]
        public void Setup()
        {
            _workbook = new HSSFWorkbook();
            _sheet = _workbook.CreateSheet();
            _formulaEvaluator = new HSSFFormulaEvaluator(_workbook);
        }

        [OneTimeTearDown]
        public void Dispose()
        {
            _workbook?.Dispose();
            _sheet = null;
            _formulaEvaluator = null;
        }

        [Test]
        public void TestMicrosoftExample1()
        {
            Utils.AddRow(_sheet, 0, "Data", "Description");
            Utils.AddRow(_sheet, 1, 4, "Years of loan");
            Utils.AddRow(_sheet, 2, -200, "Monthly payment");
            Utils.AddRow(_sheet, 3, 8000, "Amount of the loan");
            ICell cell = _sheet.GetRow(0).CreateCell(100);
            
            Utils.AssertDouble(_formulaEvaluator, cell, "RATE(A2*12, A3, A4)", 0.007701472, 0.000001);
            Utils.AssertDouble(_formulaEvaluator, cell, "RATE(A2*12, A3, A4)*12", 0.09241767, 0.000001);
        }

        [Test]
        public void TestLibreOfficeExample1()
        {
            IRow row = _sheet.CreateRow(4);
            ICell cell = row.CreateCell(0);
            Utils.AssertDouble(_formulaEvaluator, cell, "RATE(3,-10,900,1,0,0.5)", -0.7634, 0.0001);
        }

        [Test]
        public void TestLibreOfficeExample2()
        {
            IRow row = _sheet.CreateRow(5);
            ICell cell = row.CreateCell(0);
            Utils.AssertDouble(_formulaEvaluator, cell, "RATE(3,-10,900)", -0.7563, 0.0001);
        }

        // https://wiki.documentfoundation.org/Documentation/Calc_Functions/RATE
        // LibreOffice and Excel return #NUM!, but POI and NumPy return a rate below -100%
        [Test]
        public void TestLibreOfficeInfeasibleSolution()
        {
            IRow row = _sheet.CreateRow(6);
            ICell cell = row.CreateCell(0);
            Utils.AssertError(_formulaEvaluator, cell, "RATE(3,10,900,1,0,0.5)", FormulaError.NUM);
        }


        /**
         * See https://github.com/numpy/numpy-financial/blob/d02edfb65dcdf23bd571c2cded7fcd4a0528c6af/numpy_financial/tests/test_financial.py#L126
        */
        [Test]
        public void TestNumPyExample1()
        {
            double[] expected = {-0.39920185, -0.02305873, -0.41818459, 0.26513414};
            double nper = 2;
            double pmt = 0;
            double[] pv = {-593.06, -4725.38, -662.05, -428.78};
            double[] fv = {214.07, 4509.97, 224.11, 686.29};

            IRow row = _sheet.CreateRow(7);
            CultureInfo culture = CultureInfo.InvariantCulture;

            for(int i = 0; i < pv.Length; i++)
            {
                string fmla = string.Format(
                    "RATE({0}, {1}, {2}, {3}, 0, 0.1)", 
                    nper.ToString("0.00", culture), 
                    pmt.ToString("0.00", culture), 
                    pv[i].ToString("0.00", culture), 
                    fv[i].ToString("0.00", culture));

                ICell cell = row.CreateCell(i);
                Utils.AssertDouble(_formulaEvaluator, cell, fmla, expected[i], 1e-8);
            }
        }

        [Test]
        public void TestNumPyExample2() 
        {
            IRow row = _sheet.CreateRow(8);
            ICell cell = row.CreateCell(0);
            Utils.AssertDouble(_formulaEvaluator, cell, "RATE(10, 0, -3500, 10000.0, 0, 0.1)", 0.1106908537142689284704528100, 1E-6);
        }

        /**
         * RATE will return NaN, if the Newton Raphson method cannot find a
         * feasible rate within the required tolerance or number of iterations.
         * This can occur if both `pmt` and `pv` have the same sign, as it is
         * impossible to repay a loan by making further withdrawls.
         *
         * See https://github.com/numpy/numpy-financial/blob/d02edfb65dcdf23bd571c2cded7fcd4a0528c6af/numpy_financial/tests/test_financial.py#L113
         */
        [Test]
        public void TestNumPyInfeasibleSolution1()
        {
            IRow row = _sheet.CreateRow(9);
            ICell cell = row.CreateCell(0);
            Utils.AssertError(_formulaEvaluator, cell, "RATE(12, 400, 10000, 5000.0, 0, 0.1)", FormulaError.NUM);
        }

        // https://github.com/numpy/numpy-financial/blob/d02edfb65dcdf23bd571c2cded7fcd4a0528c6af/numpy_financial/tests/test_financial.py#L126
        [Test]
        public void TestNumPyInfeasibleSolution2()
        {
            IRow row = _sheet.CreateRow(10);
            ICell cell = row.CreateCell(0);
            Utils.AssertError(_formulaEvaluator, cell, "RATE(2, 0, -13.65, -329.67, 0, 0.1)", FormulaError.NUM);
        }

        [Test]
        public void TestBug65988()
        {
            IRow row = _sheet.CreateRow(11);
            ICell cell = row.CreateCell(0);
            Utils.AssertDouble(_formulaEvaluator, cell, "RATE(360.0,6.56,-2000.0)", 0.0009480170844060, 0.000001);
        }

        // The expected rates were calculated with 40 digits.
        [TestCase("RATE(20,-100,0,5000)", 0.08795351472632425)]
        [TestCase("RATE(30,-50,0,10000)", 0.11025595900197558)]
        [TestCase("RATE(10,-100,0,1500)", 0.08732052177993979)]
        [TestCase("RATE(10,-100,0,1500,1)", 0.07256740210925882)]
        [TestCase("RATE(36,-500,0,20000)", 0.005930358348505216)]
        [TestCase("RATE(20,-100,-500,5000)", 0.05583229456327924)]
        [TestCase("RATE(360,-4177.55,250000)", 0.016666679975065953)]
        public void TestSavingsPlansAndLongLoans(string formula, double expected)
        {
            AssertRate(formula, expected);
        }

        // From testRate in POI's TestDepreciationFunctions
        [TestCase("RATE(48,-200,8000)", 0.007701472488202044)]
        [TestCase("RATE(360,-1000,150000)", 0.005850253376759662)]
        [TestCase("RATE(12,-100,1000,0,1)", 0.035031530362276943)]
        [TestCase("RATE(5,-100,1000)", -0.19401852018873172)]
        [TestCase("RATE(120,-1,120.0001)", -1.3774096967678602E-08)]
        [TestCase("RATE(10,-100,1000)", 0.0)]
        [TestCase("RATE(10,-100,1000,0,0,0)", 0.0)]
        [TestCase("RATE(12,-100,1000,0,0,0)", 0.029228540769133695)]
        public void TestAccuracyAndZeroGuess(string formula, double expected)
        {
            AssertRate(formula, expected);
        }

        // From the default guess of 10%, Newton's method steps over this rate to one below -100%.
        [Test]
        public void TestRateFarAboveGuess()
        {
            AssertRate("RATE(10,-100,309.15)", 0.3000046771641615);
        }

        // The last payment offsets all or most of the future value, so the rate depends on the small terms. In the first
        // formula, one of the searches ends at -100%.
        [TestCase("RATE(6,-100,50,100)", 1.99165410140899)]
        [TestCase("RATE(1,-7107550,1425.46,7106124.51)", 2.104583799158e-5)]
        public void TestLastPaymentOffsetsFutureValue(string formula, double expected)
        {
            AssertRate(formula, expected);
        }

        // Rates next to -100% are solutions, too, if the equation is 0 there
        [TestCase("RATE(1,0,16777216,-1)", 1 / 16777216d - 1)]
        [TestCase("RATE(1,0,1000000000,-1)", 1e-9 - 1)]
        public void TestRateNextToMinusOne(string formula, double expected)
        {
            AssertRate(formula, expected);
        }

        // Next to -100%, the steps of the discounted search get tiny, although it is far from a root.
        [Test]
        public void TestGuessNextToMinusOne()
        {
            AssertRate("RATE(1,0,100,-110,0,-0.999999999)", 0.1);
        }

        // A final payment in the other direction adds a second valid rate, here -94% and -42%.
        [TestCase("RATE(36,1669.04,-10000,-100,1)", 0.1999992849468583)]
        [TestCase("RATE(20,2080.35,-10000,-5000)", 0.20000022595130712)]
        public void TestTwoValidRates(string formula, double expected)
        {
            AssertRate(formula, expected);
        }

        [TestCase("RATE(3,0,100)")]
        [TestCase("RATE(5,-100,0,100)")]
        [TestCase("RATE(4,-100,-1000,100)")]
        [TestCase("RATE(5,-0.3,0,0.1+0.2)")]
        [TestCase("RATE(1,-0.8,0.1+0.7,0,1)")]
        [TestCase("RATE(10,100,1000)")]
        [TestCase("RATE(0,-100,1000)")]
        [TestCase("RATE(180,-100,-50)")]
        [TestCase("RATE(24,-100,-50,0,1)")]
        [TestCase("RATE(240,-2.17,192.08,287775.49,0,0)")]
        [TestCase("RATE(3,-250,250,-50,1)")]
        [TestCase("RATE(6,-100,100,-100,1)")]
        public void TestNoSolution(string formula)
        {
            ICell cell = _sheet.CreateRow(12).CreateCell(0);
            Utils.AssertError(_formulaEvaluator, cell, formula, FormulaError.NUM);
        }

        private void AssertRate(string formula, double expected)
        {
            ICell cell = _sheet.CreateRow(12).CreateCell(0);
            Utils.AssertDouble(_formulaEvaluator, cell, formula, expected, 1e-12);
        }
    }
}

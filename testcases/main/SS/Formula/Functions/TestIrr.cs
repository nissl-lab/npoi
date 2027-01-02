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
    using System;
    using System.Text;
    using NUnit.Framework;using NUnit.Framework.Legacy;
    using NPOI.HSSF.UserModel;
    using NPOI.SS.UserModel;
    using TestCases.HSSF;
    using NPOI.SS.Formula.Functions;

    /**
     * Tests for {@link Irr}
     *
     * @author Marcel May
     */
    [TestFixture]
    public class TestIrr
    {
        [Test]
        public void TestIrr1()
        {
            // http://en.wikipedia.org/wiki/Internal_rate_of_return#Example
            double[] incomes = { -4000d, 1200d, 1410d, 1875d, 1050d };
            double irr = Irr.irr(incomes);
            double irrRounded = Math.Round(irr * 1000d) / 1000d;
            ClassicAssert.AreEqual(0.143d, irrRounded, "irr");

            // http://www.techonthenet.com/excel/formulas/irr.php
            incomes = new double[] { -7500d, 3000d, 5000d, 1200d, 4000d };
            irr = Irr.irr(incomes);
            irrRounded = Math.Round(irr * 100d) / 100d;
            ClassicAssert.AreEqual(0.28d, irrRounded, "irr");

            incomes = new double[] { -10000d, 3400d, 6500d, 1000d };
            irr = Irr.irr(incomes);
            irrRounded = Math.Round(irr * 100d) / 100d;
            ClassicAssert.AreEqual(0.05, irrRounded, "irr");

            incomes = new double[] { 100d, -10d, -110d };
            irr = Irr.irr(incomes);
            irrRounded = Math.Round(irr * 100d) / 100d;
            ClassicAssert.AreEqual(0.1, irrRounded, "irr");

            incomes = new double[] { -70000d, 12000, 15000 };
            irr = Irr.irr(incomes, -0.1);
            irrRounded = Math.Round(irr * 100d) / 100d;
            ClassicAssert.AreEqual(-0.44, irrRounded, "irr");
        }
        [Test]
        public void TestEvaluateInSheet()
        {
            HSSFWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet("Sheet1");
            IRow row = sheet.CreateRow(0);

            row.CreateCell(0).SetCellValue(-4000d);
            row.CreateCell(1).SetCellValue(1200d);
            row.CreateCell(2).SetCellValue(1410d);
            row.CreateCell(3).SetCellValue(1875d);
            row.CreateCell(4).SetCellValue(1050d);

            ICell cell = row.CreateCell(5);
            cell.CellFormula = ("IRR(A1:E1)");

            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            fe.ClearAllCachedResultValues();
            fe.EvaluateFormulaCell(cell);
            double res = cell.NumericCellValue;
            ClassicAssert.AreEqual(0.143d, Math.Round(res * 1000d) / 1000d);
        }
        [Test]
        public void TestIrrFromSpreadsheet()
        {
            HSSFWorkbook wb = HSSFTestDataSamples.OpenSampleWorkbook("IrrNpvTestCaseData.xls");
            ISheet sheet = wb.GetSheet("IRR-NPV");
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
            StringBuilder failures = new StringBuilder();
            int failureCount = 0;
            // TODO YK: Formulas in rows 16 and 17 operate with ArrayPtg which isn't yet supported
            // FormulaEvaluator as of r1041407 throws "Unexpected ptg class (NPOI.SS.Formula.PTG.ArrayPtg)"
            for (int rownum = 9; rownum <= 15; rownum++)
            {
                IRow row = sheet.GetRow(rownum);
                ICell cellA = row.GetCell(0);
                try
                {
                    CellValue cv = fe.Evaluate(cellA);
                    assertFormulaResult(cv, cellA);
                }
                catch (Exception e)
                {
                    if (failures.Length > 0) failures.Append('\n');
                    failures.Append("Row[" + (cellA.RowIndex + 1) + "]: " + cellA.CellFormula + " ");
                    failures.Append(e.Message);
                    failureCount++;
                }

                ICell cellC = row.GetCell(2); //IRR-NPV relationship: NPV(IRR(values), values) = 0
                try
                {
                    CellValue cv = fe.Evaluate(cellC);
                    ClassicAssert.AreEqual(0, cv.NumberValue, 0.0001);  // should agree within 0.01%
                }
                catch (Exception e)
                {
                    if (failures.Length > 0) failures.Append('\n');
                    failures.Append("Row[" + (cellC.RowIndex + 1) + "]: " + cellC.CellFormula + " ");
                    failures.Append(e.Message);
                    failureCount++;
                }
            }

            if (failures.Length > 0)
            {
                throw new AssertionException(failureCount + " IRR assertions failed:\n" + failures.ToString());
            }

        }

        [Test]
        public void TestMicrosoftExample()
        {
            // https://support.microsoft.com/en-us/office/irr-function-64925eaa-9988-495b-b290-3ad0c163c1bc
            using (HSSFWorkbook wb = new HSSFWorkbook())
            {
                ISheet sheet = wb.CreateSheet();
                double[] cashFlows = { -70000, 12000, 15000, 18000, 21000, 26000 };
                for (int i = 0; i < cashFlows.Length; i++)
                {
                    sheet.CreateRow(i).CreateCell(0).SetCellValue(cashFlows[i]);
                }
                ICell cell = sheet.GetRow(0).CreateCell(1);
                IFormulaEvaluator fe = wb.GetCreationHelper().CreateFormulaEvaluator();
                AssertNumber(-0.02124484827341093, fe, cell, "IRR(A1:A5)", 1E-7);
                AssertNumber(0.08663094803653162, fe, cell, "IRR(A1:A6)", 1E-7);
                AssertNumber(-0.44350694133474067, fe, cell, "IRR(A1:A3,-0.1)", 1E-7);
                // without a guess, Newton-Raphson converges to -138.5%
                AssertNumber(-0.44350694133474067, fe, cell, "IRR(A1:A3)", 1E-7);
            }
        }

        [Test]
        public void TestBug64137()
        {
            double[] incomes = {-30000.0, -49970.7425, 29.2575, 146.2875, 380.34749999999997, 581.5, 581.5,
                731.4374999999999, 731.4374999999999, 731.4374999999999, 877.725, 877.725, 877.725, 1024.0125,
                1024.0125, 1024.0125, 1170.3, 1170.3, 1170.3, 1170.3, 1316.5874999999999, 1316.5874999999999,
                1316.5874999999999, 1316.5874999999999, 1462.8749999999998, 1462.8749999999998, 1462.8749999999998,
                1462.8749999999998, 1462.8749999999998, 1462.8749999999998, 1462.8749999999998, 1462.8749999999998,
                1462.8749999999998, 1462.8749999999998, 1462.8749999999998, 1462.8749999999998, 1462.8749999999998,
                1462.8749999999998, 1462.8749999999998, 1462.8749999999998, 1462.8749999999998, 1462.8749999999998,
                1462.8749999999998, 1462.8749999999998, 1462.8749999999998, 10000.0};
            ClassicAssert.AreEqual(-0.009463562705856032, Irr.irr(incomes), 1E-4);
        }

        [Test]
        public void TestDivergenceIsRescuedByBracketedFallback()
        {
            // from this guess, plain Newton-Raphson overshoots far outside the domain
            double[] incomes = { -1000, 0, 0, 0, 0, 0, 0, 0, 0, 6000 };
            ClassicAssert.AreEqual(Math.Pow(6.0, 1.0 / 9) - 1, Irr.irr(incomes, 9.0), 1E-7);
        }

        [Test]
        public void TestNeverReturnsRateAtOrBelowMinus100Percent()
        {
            // the NPV of {-2, 1, 1} is zero at 0% and at -150%
            ClassicAssert.AreEqual(0.0, Irr.irr(new double[] { -2, 1, 1 }, -1.4), 1E-7);
        }

        [Test]
        public void TestNoValidIrrReturnsNaN()
        {
            ClassicAssert.IsNaN(Irr.irr(new double[] { 100, 50, 60 }));
            // the NPV polynomial has no real root
            ClassicAssert.IsNaN(Irr.irr(new double[] { -1, 3, -2.5 }));
        }

        [TestCase("IRR({-100,0,121})", 0.1)]
        [TestCase("IRR({-100,0,0,150})", 0.14471424254546)]
        [TestCase("IRR({0,-100,110})", 0.1)]
        [TestCase("IRR({-100,110,0})", 0.1)]
        [TestCase("IRR({-100,0,50})", -0.292893218813435)]
        [TestCase("IRR({-100,50})", -0.5)]
        [TestCase("IRR({100,-110})", 0.1)]
        [TestCase("IRR({-100,1})", -0.99)]
        public void TestShortCashFlows(string formula, double expected)
        {
            // the values are the ones Excel gives
            using (HSSFWorkbook wb = new HSSFWorkbook())
            {
                ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
                AssertNumber(expected, new HSSFFormulaEvaluator(wb), cell, formula, 1E-9);
            }
        }

        [TestCase("IRR({0,0,0})")]
        [TestCase("IRR({-100})")]
        [TestCase("IRR({100})")]
        [TestCase("IRR({-100,-50})")]
        [TestCase("IRR({100,50})")]
        [TestCase("IRR({-100,0})")]
        [TestCase("IRR({0,100})")]
        public void TestNoChangeOfSign(string formula)
        {
            // Excel gives #NUM! unless there is a positive and a negative value
            using (HSSFWorkbook wb = new HSSFWorkbook())
            {
                ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
                cell.CellFormula = formula;
                CellValue cv = new HSSFFormulaEvaluator(wb).Evaluate(cell);
                ClassicAssert.AreEqual(CellType.Error, cv.CellType, formula);
                ClassicAssert.AreEqual(FormulaError.NUM.Code, cv.ErrorValue, formula);
            }
        }

        private static void AssertNumber(double expected, IFormulaEvaluator fe, ICell cell, string formula, double delta)
        {
            cell.CellFormula = formula;
            fe.NotifyUpdateCell(cell);
            CellValue cv = fe.Evaluate(cell);
            ClassicAssert.AreEqual(CellType.Numeric, cv.CellType, formula);
            ClassicAssert.AreEqual(expected, cv.NumberValue, delta, formula);
        }

        private static void assertFormulaResult(CellValue cv, ICell cell)
        {
            double actualValue = cv.NumberValue;
            double expectedValue = cell.NumericCellValue; // cached formula result calculated by Excel
            ClassicAssert.AreEqual(CellType.Numeric, cv.CellType, "Invalid formula result: " + cv.ToString());
            ClassicAssert.AreEqual(expectedValue, actualValue, 1E-4); // should agree within 0.01%
        }
    }

}
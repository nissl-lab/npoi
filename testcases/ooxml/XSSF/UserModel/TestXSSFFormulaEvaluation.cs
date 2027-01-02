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

using TestCases.SS.UserModel;
using NUnit.Framework;using NUnit.Framework.Legacy;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using System;
using System.Collections.Generic;
using TestCases.HSSF;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.XSSF;
using NPOI.XSSF.UserModel;

namespace TestCases.XSSF.UserModel
{

    [TestFixture]
    public class TestXSSFFormulaEvaluation : BaseTestFormulaEvaluator
    {

        public TestXSSFFormulaEvaluation()
            : base(XSSFITestDataProvider.instance)
        {

        }

        [Test]
        public void TestSharedFormulas()
        {
            BaseTestSharedFormulas("shared_formulas.xlsx");
        }
        [Test]
        public void TestSharedFormulas_EvaluateInCell()
        {
            XSSFWorkbook wb = (XSSFWorkbook)_testDataProvider.OpenSampleWorkbook("49872.xlsx");
            IFormulaEvaluator Evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();
            ISheet sheet = wb.GetSheetAt(0);

            double result = 3.0;

            // B3 is a master shared formula, C3 and D3 don't have the formula written in their f element.
            // Instead, the attribute si for a particular cell is used to figure what the formula expression
            // should be based on the cell's relative location to the master formula, e.g.
            // B3:        <f t="shared" ref="B3:D3" si="0">B1+B2</f>
            // C3 and D3: <f t="shared" si="0"/>

            // Get B3 and Evaluate it in the cell
            ICell b3 = sheet.GetRow(2).GetCell(1);
            ClassicAssert.AreEqual(result, Evaluator.EvaluateInCell(b3).NumericCellValue, 0);

            //at this point the master formula is gone, but we are still able to Evaluate dependent cells
            ICell c3 = sheet.GetRow(2).GetCell(2);
            ClassicAssert.AreEqual(result, Evaluator.EvaluateInCell(c3).NumericCellValue, 0);

            ICell d3 = sheet.GetRow(2).GetCell(3);
            ClassicAssert.AreEqual(result, Evaluator.EvaluateInCell(d3).NumericCellValue, 0);

            wb.Close();
        }

        // Sheet "Order" has article numbers in column A and three shared formulas: columns B and C refer to
        // sheet "Prices", column D refers to its own sheet by name. NPOI cannot create shared formulas, so
        // they are set in the CT_CellFormula of the cells and read back.
        private static XSSFWorkbook OpenWorkbookWithSheetReferencesInSharedFormulas()
        {
            using XSSFWorkbook wb = new XSSFWorkbook();
            ISheet order = wb.CreateSheet("Order");
            ISheet prices = wb.CreateSheet("Prices");
            string[] formulas = { "VLOOKUP(A1,Prices!$A$1:$B$3,2,FALSE)", "Prices!B1*2", "Order!A1+1" };
            for (int i = 0; i < 3; i++)
            {
                IRow price = prices.CreateRow(i);
                price.CreateCell(0).SetCellValue(i + 1);
                price.CreateCell(1).SetCellValue((i + 1) * 10);

                IRow row = order.CreateRow(i);
                row.CreateCell(0).SetCellValue(3 - i);
                for (int j = 0; j < formulas.Length; j++)
                {
                    XSSFCell cell = (XSSFCell)row.CreateCell(j + 1);
                    CT_CellFormula f = new CT_CellFormula();
                    f.t = ST_CellFormulaType.shared;
                    f.si = (uint)j;
                    if (i == 0)
                    {
                        f.@ref = new CellRangeAddress(0, 2, j + 1, j + 1).FormatAsString();
                        f.Value = formulas[j];
                    }
                    cell.GetCTCell().f = f;
                }
            }
            return XSSFTestDataSamples.WriteOutAndReadBack(wb);
        }

        private static void AssertFormulaRow(IRow row, string formulaB, string formulaC, string formulaD,
            double valueB, double valueC, double valueD)
        {
            ClassicAssert.AreEqual(formulaB, row.GetCell(1).CellFormula);
            ClassicAssert.AreEqual(formulaC, row.GetCell(2).CellFormula);
            ClassicAssert.AreEqual(formulaD, row.GetCell(3).CellFormula);

            IFormulaEvaluator evaluator = row.Sheet.Workbook.GetCreationHelper().CreateFormulaEvaluator();
            ClassicAssert.AreEqual(valueB, evaluator.Evaluate(row.GetCell(1)).NumberValue);
            ClassicAssert.AreEqual(valueC, evaluator.Evaluate(row.GetCell(2)).NumberValue);
            ClassicAssert.AreEqual(valueD, evaluator.Evaluate(row.GetCell(3)).NumberValue);
        }

        [Test]
        public void TestSharedFormulasKeepTheSheetOfReferences()
        {
            using XSSFWorkbook wb = OpenWorkbookWithSheetReferencesInSharedFormulas();
            ISheet order = wb.GetSheet("Order");

            AssertFormulaRow(order.GetRow(0), "VLOOKUP(A1,Prices!$A$1:$B$3,2,FALSE)", "Prices!B1*2", "Order!A1+1", 30, 20, 4);
            AssertFormulaRow(order.GetRow(1), "VLOOKUP(A2,Prices!$A$1:$B$3,2,FALSE)", "Prices!B2*2", "Order!A2+1", 20, 40, 3);
            AssertFormulaRow(order.GetRow(2), "VLOOKUP(A3,Prices!$A$1:$B$3,2,FALSE)", "Prices!B3*2", "Order!A3+1", 10, 60, 2);
        }

        [Test]
        public void TestNewMasterOfSharedFormulaKeepsTheSheetOfReferences()
        {
            using XSSFWorkbook wb = OpenWorkbookWithSheetReferencesInSharedFormulas();
            // row 2 takes over the groups, so its formulas are written to the file
            for (int j = 1; j <= 3; j++)
            {
                wb.GetSheet("Order").GetRow(0).GetCell(j).SetCellFormula("1+1");
            }

            using XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            ISheet order = wb2.GetSheet("Order");
            ClassicAssert.AreEqual("Prices!B2*2", ((XSSFCell)order.GetRow(1).GetCell(2)).GetCTCell().f.Value);
            AssertFormulaRow(order.GetRow(0), "1+1", "1+1", "1+1", 2, 2, 2);
            AssertFormulaRow(order.GetRow(1), "VLOOKUP(A2,Prices!$A$1:$B$3,2,FALSE)", "Prices!B2*2", "Order!A2+1", 20, 40, 3);
            AssertFormulaRow(order.GetRow(2), "VLOOKUP(A3,Prices!$A$1:$B$3,2,FALSE)", "Prices!B3*2", "Order!A3+1", 10, 60, 2);
        }

        [Test]
        public void TestRenameSheetOfReferencesInSharedFormulas()
        {
            using XSSFWorkbook wb = OpenWorkbookWithSheetReferencesInSharedFormulas();
            wb.SetSheetName(0, "Order 2");
            wb.SetSheetName(1, "Prices 2");
            using XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb);

            foreach (XSSFWorkbook workbook in new XSSFWorkbook[] { wb, wb2 })
            {
                ISheet order = workbook.GetSheet("Order 2");
                AssertFormulaRow(order.GetRow(0), "VLOOKUP(A1,'Prices 2'!$A$1:$B$3,2,FALSE)", "'Prices 2'!B1*2", "'Order 2'!A1+1", 30, 20, 4);
                AssertFormulaRow(order.GetRow(2), "VLOOKUP(A3,'Prices 2'!$A$1:$B$3,2,FALSE)", "'Prices 2'!B3*2", "'Order 2'!A3+1", 10, 60, 2);
            }

            // a name that starts with a dot has to be quoted too
            wb2.SetSheetName(0, ".Order");
            using XSSFWorkbook wb3 = XSSFTestDataSamples.WriteOutAndReadBack(wb2);
            AssertFormulaRow(wb3.GetSheet(".Order").GetRow(2), "VLOOKUP(A3,'Prices 2'!$A$1:$B$3,2,FALSE)", "'Prices 2'!B3*2", "'.Order'!A3+1", 10, 60, 2);
        }

        /**
         * Evaluation of cell references with column indexes greater than 255. See bugzilla 50096
         */
        [Test]
        public void TestEvaluateColumnGreaterThan255()
        {
            XSSFWorkbook wb = (XSSFWorkbook)_testDataProvider.OpenSampleWorkbook("50096.xlsx");
            IFormulaEvaluator Evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();

            /**
             *  The first row simply Contains the numbers 1 - 300.
             *  The second row simply refers to the cell value above in the first row by a simple formula.
             */
            for (int i = 245; i < 265; i++)
            {
                ICell cell_noformula = wb.GetSheetAt(0).GetRow(0).GetCell(i);
                ICell cell_formula = wb.GetSheetAt(0).GetRow(1).GetCell(i);

                CellReference ref_noformula = new CellReference(cell_noformula.RowIndex, cell_noformula.ColumnIndex);
                var ref_formula = new CellReference(cell_formula.RowIndex, cell_formula.ColumnIndex);
                String fmla = cell_formula.CellFormula;
                // assure that the formula refers to the cell above.
                // the check below is 'deep' and involves conversion of the shared formula:
                // in the sample file a shared formula in GN1 is spanned in the range GN2:IY2,
                ClassicAssert.AreEqual(ref_noformula.FormatAsString(), fmla);

                CellValue cv_noformula = Evaluator.Evaluate(cell_noformula);
                CellValue cv_formula = Evaluator.Evaluate(cell_formula);
                ClassicAssert.AreEqual(cv_noformula.NumberValue, cv_formula.NumberValue, 0, "Wrong Evaluation result in " + ref_formula.FormatAsString());
            }

            wb.Close();
        }

        /**
     * Related to bugs #56737 and #56752 - XSSF workbooks which have
     *  formulas that refer to cells and named ranges in multiple other
     *  workbooks, both HSSF and XSSF ones
     */
        [Test]
        public void TestReferencesToOtherWorkbooks()
        {
            XSSFWorkbook wb = (XSSFWorkbook)_testDataProvider.OpenSampleWorkbook("ref2-56737.xlsx");
            XSSFFormulaEvaluator evaluator = wb.GetCreationHelper().CreateFormulaEvaluator() as XSSFFormulaEvaluator;
            XSSFSheet s = wb.GetSheetAt(0) as XSSFSheet;

            // References to a .xlsx file
            IRow rXSLX = s.GetRow(2);
            ICell cXSLX_cell = rXSLX.GetCell(4);
            ICell cXSLX_sNR = rXSLX.GetCell(6);
            ICell cXSLX_gNR = rXSLX.GetCell(8);
            ClassicAssert.AreEqual("[1]Uses!$A$1", cXSLX_cell.CellFormula);
            ClassicAssert.AreEqual("[1]Defines!NR_To_A1", cXSLX_sNR.CellFormula);
            ClassicAssert.AreEqual("[1]!NR_Global_B2", cXSLX_gNR.CellFormula);

            ClassicAssert.AreEqual("Hello!", cXSLX_cell.StringCellValue);
            ClassicAssert.AreEqual("Test A1", cXSLX_sNR.StringCellValue);
            ClassicAssert.AreEqual(142.0, cXSLX_gNR.NumericCellValue, 0);

            // References to a .xls file
            IRow rXSL = s.GetRow(4);
            ICell cXSL_cell = rXSL.GetCell(4);
            ICell cXSL_sNR = rXSL.GetCell(6);
            ICell cXSL_gNR = rXSL.GetCell(8);
            ClassicAssert.AreEqual("[2]Uses!$C$1", cXSL_cell.CellFormula);
            ClassicAssert.AreEqual("[2]Defines!NR_To_A1", cXSL_sNR.CellFormula);
            ClassicAssert.AreEqual("[2]!NR_Global_B2", cXSL_gNR.CellFormula);

            ClassicAssert.AreEqual("Hello!", cXSL_cell.StringCellValue);
            ClassicAssert.AreEqual("Test A1", cXSL_sNR.StringCellValue);
            ClassicAssert.AreEqual(142.0, cXSL_gNR.NumericCellValue, 0);

            // Try to Evaluate without references, won't work
            // (At least, not unit we fix bug #56752 that is1)
            try
            {
                evaluator.Evaluate(cXSL_cell);
                Assert.Fail("Without a fix for #56752, shouldn't be able to Evaluate a " +
                     "reference to a non-provided linked workbook");
            }
            catch (Exception)
            {
            }

            // Setup the environment
            Dictionary<String, IFormulaEvaluator> evaluators = new Dictionary<String, IFormulaEvaluator>();
            evaluators.Add("ref2-56737.xlsx", evaluator);
            evaluators.Add("56737.xlsx",
                    _testDataProvider.OpenSampleWorkbook("56737.xlsx").GetCreationHelper().CreateFormulaEvaluator());
            evaluators.Add("56737.xls",
                    HSSFTestDataSamples.OpenSampleWorkbook("56737.xls").GetCreationHelper().CreateFormulaEvaluator());
            evaluator.SetupReferencedWorkbooks(evaluators);

            // Try Evaluating all of them, ensure we don't blow up
            foreach (IRow r in s)
            {
                foreach (ICell c in r)
                {
                    // TODO Fix and enable
                    evaluator.Evaluate(c);
                }
            }

            // And evaluate the other way too
            evaluator.EvaluateAll();

            // Static evaluator won't work, as no references passed in
            try
            {
                XSSFFormulaEvaluator.EvaluateAllFormulaCells(wb);
                Assert.Fail("Static method lacks references, shouldn't work");
            }
            catch (Exception)
            {
                // expected here
            }


            // Evaluate specific cells and check results
            ClassicAssert.AreEqual("\"Hello!\"", evaluator.Evaluate(cXSLX_cell).FormatAsString());
            ClassicAssert.AreEqual("\"Test A1\"", evaluator.Evaluate(cXSLX_sNR).FormatAsString());
            //ClassicAssert.AreEqual("142.0", evaluator.Evaluate(cXSLX_gNR).FormatAsString());
            ClassicAssert.AreEqual("142", evaluator.Evaluate(cXSLX_gNR).FormatAsString());

            ClassicAssert.AreEqual("\"Hello!\"", evaluator.Evaluate(cXSL_cell).FormatAsString());
            ClassicAssert.AreEqual("\"Test A1\"", evaluator.Evaluate(cXSL_sNR).FormatAsString());
            //ClassicAssert.AreEqual("142.0", evaluator.Evaluate(cXSL_gNR).FormatAsString());
            ClassicAssert.AreEqual("142", evaluator.Evaluate(cXSL_gNR).FormatAsString());

            // Add another formula referencing these workbooks
            ICell cXSL_cell2 = rXSL.CreateCell(40);
            cXSL_cell2.CellFormula = (/*setter*/"[56737.xls]Uses!$C$1");
            // TODO Shouldn't it become [2] like the others?
            ClassicAssert.AreEqual("[56737.xls]Uses!$C$1", cXSL_cell2.CellFormula);
            ClassicAssert.AreEqual("\"Hello!\"", evaluator.Evaluate(cXSL_cell2).FormatAsString());


            // Now add a formula that refers to yet another (different) workbook
            // Won't work without the workbook being linked
            ICell cXSLX_nw_cell = rXSLX.CreateCell(42);
            try
            {
                cXSLX_nw_cell.CellFormula = (/*setter*/"[alt.xlsx]Sheet1!$A$1");
                Assert.Fail("New workbook not linked, shouldn't be able to Add");
            }
            catch (Exception) { }

            // Link and re-try
            IWorkbook alt = new XSSFWorkbook();
            try
            {
                alt.CreateSheet().CreateRow(0).CreateCell(0).SetCellValue("In another workbook");
                // TODO Implement the rest of this, see bug #57184
                /*
                            wb.linkExternalWorkbook("alt.xlsx", alt);

                            cXSLX_nw_cell.setCellFormula("[alt.xlsx]Sheet1!$A$1");
                            // Check it - TODO Is this correct? Or should it become [3]Sheet1!$A$1 ?
                            ClassicAssert.AreEqual("[alt.xlsx]Sheet1!$A$1", cXSLX_nw_cell.getCellFormula());

                            // Evaluate it, without a link to that workbook
                            try {
                                evaluator.evaluate(cXSLX_nw_cell);
                                fail("No cached value and no link to workbook, shouldn't evaluate");
                            } catch(Exception e) {}

                            // Add a link, check it does
                            evaluators.put("alt.xlsx", alt.getCreationHelper().createFormulaEvaluator());
                            evaluator.setupReferencedWorkbooks(evaluators);

                            evaluator.evaluate(cXSLX_nw_cell);
                            ClassicAssert.AreEqual("In another workbook", cXSLX_nw_cell.getStringCellValue());
                */
            }
            finally
            {
                alt.Close();
            }
            wb.Close();
        }

        /**
         * If a formula references cells or named ranges in another workbook,
         *  but that isn't available at Evaluation time, the cached values
         *  should be used instead
         * TODO Add the support then add a unit test
         * See bug #56752
         */
        [Test]
        public void TestCachedReferencesToOtherWorkbooks()
        {
            // TODO
        }
        /**
         * A handful of functions (such as SUM, COUNTA, MIN) support
         *  multi-sheet references (eg Sheet1:Sheet3!A1 = Cell A1 from
         *  Sheets 1 through Sheet 3).
         * This test, based on common test files for HSSF and XSSF, Checks
         *  that we can correctly Evaluate these
         */
        [Test]
        public void TestMultiSheetReferencesHSSFandXSSF()
        {
            IWorkbook wb1 = HSSFTestDataSamples.OpenSampleWorkbook("55906-MultiSheetRefs.xls");
            IWorkbook wb2 = XSSFTestDataSamples.OpenSampleWorkbook("55906-MultiSheetRefs.xlsx");

            foreach (IWorkbook wb in new IWorkbook[] { wb1, wb2 })
            {
                IFormulaEvaluator Evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();
                ISheet s1 = wb.GetSheetAt(0);


                // Simple SUM over numbers
                ICell sumF = s1.GetRow(2).GetCell(0);
                ClassicAssert.IsNotNull(sumF);
                ClassicAssert.AreEqual("SUM(Sheet1:Sheet3!A1)", sumF.CellFormula);
                ClassicAssert.AreEqual("66", Evaluator.Evaluate(sumF).FormatAsString(), "Failed for " + wb.GetType());


                // Various Stats formulas on numbers
                ICell avgF = s1.GetRow(2).GetCell(1);
                ClassicAssert.IsNotNull(avgF);
                ClassicAssert.AreEqual("AVERAGE(Sheet1:Sheet3!A1)", avgF.CellFormula);
                ClassicAssert.AreEqual("22", Evaluator.Evaluate(avgF).FormatAsString());

                ICell minF = s1.GetRow(3).GetCell(1);
                ClassicAssert.IsNotNull(minF);
                ClassicAssert.AreEqual("MIN(Sheet1:Sheet3!A$1)", minF.CellFormula);
                ClassicAssert.AreEqual("11", Evaluator.Evaluate(minF).FormatAsString());

                ICell maxF = s1.GetRow(4).GetCell(1);
                ClassicAssert.IsNotNull(maxF);
                ClassicAssert.AreEqual("MAX(Sheet1:Sheet3!A$1)", maxF.CellFormula);
                ClassicAssert.AreEqual("33", Evaluator.Evaluate(maxF).FormatAsString());

                ICell countF = s1.GetRow(5).GetCell(1);
                ClassicAssert.IsNotNull(countF);
                ClassicAssert.AreEqual("COUNT(Sheet1:Sheet3!A$1)", countF.CellFormula);
                ClassicAssert.AreEqual("3", Evaluator.Evaluate(countF).FormatAsString());


                // Various CountAs on Strings
                ICell countA_1F = s1.GetRow(2).GetCell(2);
                ClassicAssert.IsNotNull(countA_1F);
                ClassicAssert.AreEqual("COUNTA(Sheet1:Sheet3!C1)", countA_1F.CellFormula);
                ClassicAssert.AreEqual("3", Evaluator.Evaluate(countA_1F).FormatAsString());

                ICell countA_2F = s1.GetRow(2).GetCell(3);
                ClassicAssert.IsNotNull(countA_2F);
                ClassicAssert.AreEqual("COUNTA(Sheet1:Sheet3!D1)", countA_2F.CellFormula);
                ClassicAssert.AreEqual("0", Evaluator.Evaluate(countA_2F).FormatAsString());

                ICell countA_3F = s1.GetRow(2).GetCell(4);
                ClassicAssert.IsNotNull(countA_3F);
                ClassicAssert.AreEqual("COUNTA(Sheet1:Sheet3!E1)", countA_3F.CellFormula);
                ClassicAssert.AreEqual("3", Evaluator.Evaluate(countA_3F).FormatAsString());
            }

            wb2.Close();
            wb1.Close();
        }
        /**
         * A handful of functions (such as SUM, COUNTA, MIN) support
         *  multi-sheet areas (eg Sheet1:Sheet3!A1:B2 = Cell A1 to Cell B2,
         *  from Sheets 1 through Sheet 3).
         * This test, based on common test files for HSSF and XSSF, checks
         *  that we can correctly evaluate these
         */
        [Test]
        public void TestMultiSheetAreasHSSFandXSSF()
        {
            IWorkbook wb1 = HSSFTestDataSamples.OpenSampleWorkbook("55906-MultiSheetRefs.xls");
            IWorkbook wb2 = XSSFTestDataSamples.OpenSampleWorkbook("55906-MultiSheetRefs.xlsx");

            foreach (IWorkbook wb in new IWorkbook[] { wb1, wb2 })
            {
                IFormulaEvaluator Evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();
                ISheet s1 = wb.GetSheetAt(0);


                // SUM over a range
                ICell sumFA = s1.GetRow(2).GetCell(7);
                ClassicAssert.IsNotNull(sumFA);
                ClassicAssert.AreEqual("SUM(Sheet1:Sheet3!A1:B2)", sumFA.CellFormula);
                ClassicAssert.AreEqual("110", Evaluator.Evaluate(sumFA).FormatAsString(), "Failed for " + wb.GetType());


                // Various Stats formulas on ranges of numbers
                ICell avgFA = s1.GetRow(2).GetCell(8);
                ClassicAssert.IsNotNull(avgFA);
                ClassicAssert.AreEqual("AVERAGE(Sheet1:Sheet3!A1:B2)", avgFA.CellFormula);
                ClassicAssert.AreEqual("27.5", Evaluator.Evaluate(avgFA).FormatAsString());

                ICell minFA = s1.GetRow(3).GetCell(8);
                ClassicAssert.IsNotNull(minFA);
                ClassicAssert.AreEqual("MIN(Sheet1:Sheet3!A$1:B$2)", minFA.CellFormula);
                ClassicAssert.AreEqual("11", Evaluator.Evaluate(minFA).FormatAsString());

                ICell maxFA = s1.GetRow(4).GetCell(8);
                ClassicAssert.IsNotNull(maxFA);
                ClassicAssert.AreEqual("MAX(Sheet1:Sheet3!A$1:B$2)", maxFA.CellFormula);
                ClassicAssert.AreEqual("44", Evaluator.Evaluate(maxFA).FormatAsString());

                ICell countFA = s1.GetRow(5).GetCell(8);
                ClassicAssert.IsNotNull(countFA);
                ClassicAssert.AreEqual("COUNT(Sheet1:Sheet3!$A$1:$B$2)", countFA.CellFormula);
                ClassicAssert.AreEqual("4", Evaluator.Evaluate(countFA).FormatAsString());

            }

            wb2.Close();
            wb1.Close();
        }

        // bug 57721
        [Test]
        public void structuredReferences()
        {
            verifyAllFormulasInWorkbookCanBeEvaluated("evaluate_formula_with_structured_table_references.xlsx");
        }

        // bug 57840
        [Ignore("Takes over a minute to evaluate all formulas in this large workbook. Run this test when profiling for formula evaluation speed.")]
        [Test]
        public void TestLotsOfFormulasWithStructuredReferencesToCalculatedTableColumns()
        {
            verifyAllFormulasInWorkbookCanBeEvaluated("StructuredRefs-lots-with-lookups.xlsx");
        }
        // FIXME: use junit4 parameterization
        private static void verifyAllFormulasInWorkbookCanBeEvaluated(String sampleWorkbook)
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook(sampleWorkbook);
            XSSFFormulaEvaluator.EvaluateAllFormulaCells(wb);
            wb.Close();
        }


        [Test]
        public void Test59736()
        {
            IWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("59736.xlsx");
            IFormulaEvaluator evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();
            ICell cell = wb.GetSheetAt(0).GetRow(0).GetCell(0);
            ClassicAssert.AreEqual(1, cell.NumericCellValue, 0.001);
            cell = wb.GetSheetAt(0).GetRow(1).GetCell(0);
            CellValue value = evaluator.Evaluate(cell);
            ClassicAssert.AreEqual(1, value.NumberValue, 0.001);
            cell = wb.GetSheetAt(0).GetRow(2).GetCell(0);
            value = evaluator.Evaluate(cell);
            ClassicAssert.AreEqual(1, value.NumberValue, 0.001);
        }

        [Test]
        public void EvaluateInCellReturnsSameDataType()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            wb.CreateSheet().CreateRow(0).CreateCell(0);
            XSSFFormulaEvaluator evaluator = wb.GetCreationHelper().CreateFormulaEvaluator() as XSSFFormulaEvaluator;
            XSSFCell cell = wb.GetSheetAt(0).GetRow(0).GetCell(0) as XSSFCell;
            XSSFCell same = evaluator.EvaluateInCell(cell) as XSSFCell;
            //assertSame(cell, same);
            ClassicAssert.AreSame(cell, same);
            wb.Close();
        }

        [Test]
        public void TestBug61468()
        {
            IWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("simple-monthly-budget.xlsx");
            IFormulaEvaluator evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();
            ICell cell = wb.GetSheetAt(0).GetRow(8).GetCell(4);
            ClassicAssert.AreEqual(3750, cell.NumericCellValue, 0.001);

            CellValue value = evaluator.Evaluate(cell);
            ClassicAssert.AreEqual(3750, value.NumberValue, 0.001);
        }

        [Test]
        public void TestNPOIIssue_1057()
        {
            BaseTestNPOIIssue_1057("xparams.xlsx", "xinstall.xlsx");
        }

        /// <summary>
        /// POI bugs 60848 and 65907: one such formula also made EvaluateAll() throw for the whole workbook.
        /// </summary>
        [Test]
        public void TestBug60848_SumproductWithOperators()
        {
            using XSSFWorkbook wb = new XSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            for (int i = 4; i < 8; i++)
            {
                sheet.CreateRow(i).CreateCell(1).SetCellValue(i);
            }
            IRow row = sheet.CreateRow(2);
            ICell unaryMinus = row.CreateCell(0);
            unaryMinus.SetCellFormula("SUMPRODUCT(--(B5:B20))");
            ICell product = row.CreateCell(1);
            product.SetCellFormula("SUMPRODUCT((B5:B8>5)*B5:B8)");

            wb.GetCreationHelper().CreateFormulaEvaluator().EvaluateAll();

            ClassicAssert.AreEqual(22, unaryMinus.NumericCellValue);
            ClassicAssert.AreEqual(13, product.NumericCellValue);
        }
    }

}

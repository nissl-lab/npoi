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
    using NUnit.Framework;using NUnit.Framework.Legacy;
    using NPOI.HSSF.UserModel;
    using NPOI.SS.UserModel;
    [TestFixture]
    public class TestAddress
    {
        [Test]
        public void TestAddress1()
        {
            HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);

            String formulaText = "ADDRESS(1,2)";
            ConfirmResult(fe, cell, formulaText, "$B$1");

            formulaText = "ADDRESS(1,2,)";					// with explicitly empty third parameter
            ConfirmResult(fe, cell, formulaText, "$B$1");

            formulaText = "ADDRESS(22,44)";
            ConfirmResult(fe, cell, formulaText, "$AR$22");

            formulaText = "ADDRESS(1,1)";
            ConfirmResult(fe, cell, formulaText, "$A$1");

            formulaText = "ADDRESS(1,128)";
            ConfirmResult(fe, cell, formulaText, "$DX$1");

            formulaText = "ADDRESS(1,512)";
            ConfirmResult(fe, cell, formulaText, "$SR$1");

            formulaText = "ADDRESS(1,1000)";
            ConfirmResult(fe, cell, formulaText, "$ALL$1");

            formulaText = "ADDRESS(1,10000)";
            ConfirmResult(fe, cell, formulaText, "$NTP$1");

            formulaText = "ADDRESS(2,3)";
            ConfirmResult(fe, cell, formulaText, "$C$2");

            formulaText = "ADDRESS(2,3,2)";
            ConfirmResult(fe, cell, formulaText, "C$2");

            formulaText = "ADDRESS(2,3,2,,\"EXCEL SHEET\")";
            ConfirmResult(fe, cell, formulaText, "'EXCEL SHEET'!C$2");

            formulaText = "ADDRESS(2,3,3,TRUE,\"[Book1]Sheet1\")";
            ConfirmResult(fe, cell, formulaText, "'[Book1]Sheet1'!$C2");
        }

        [Test]
        public void TestR1C1Style()
        {
            HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
            HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);

            // examples from the Excel documentation of ADDRESS
            ConfirmResult(fe, cell, "ADDRESS(2,3,1,FALSE)", "R2C3");
            ConfirmResult(fe, cell, "ADDRESS(2,3,2,FALSE)", "R2C[3]");
            ConfirmResult(fe, cell, "ADDRESS(2,3,3,FALSE)", "R[2]C3");
            ConfirmResult(fe, cell, "ADDRESS(2,3,4,FALSE)", "R[2]C[3]");
            ConfirmResult(fe, cell, "ADDRESS(2,3,1,FALSE,\"[Book1]Sheet1\")", "'[Book1]Sheet1'!R2C3");
            ConfirmResult(fe, cell, "ADDRESS(2,3,1,FALSE,\"EXCEL SHEET\")", "'EXCEL SHEET'!R2C3");

            ConfirmResult(fe, cell, "ADDRESS(22,44,,FALSE)", "R22C44");
            ConfirmResult(fe, cell, "ADDRESS(22,44,1,0)", "R22C44");
            ConfirmResult(fe, cell, "ADDRESS(22,44,1,1)", "$AR$22");
            ConfirmResult(fe, cell, "ADDRESS(22,44,1,TRUE)", "$AR$22");
            ConfirmResult(fe, cell, "ADDRESS(22,44,1,)", "$AR$22");
            ConfirmResult(fe, cell, "ADDRESS(22,44,4,,\"Sheet1\")", "Sheet1!AR22");
            // a reference to a blank cell counts as FALSE, unlike an empty argument
            ConfirmResult(fe, cell, "ADDRESS(22,44,1,Z50)", "R22C44");

            ConfirmValueError(fe, cell, "ADDRESS(22,44,1,\"abc\")");
        }

        // the expected results in the next two tests were read from Excel
        [TestCase("ADDRESS(0,3,1,FALSE)")]
        [TestCase("ADDRESS(2,0,1,FALSE)")]
        [TestCase("ADDRESS(-1,3,1,FALSE)")]
        [TestCase("ADDRESS(2,-1,1,FALSE)")]
        [TestCase("ADDRESS(0,3,2,FALSE)")]
        [TestCase("ADDRESS(-1,3,2,FALSE)")]
        [TestCase("ADDRESS(2,0,3,FALSE)")]
        [TestCase("ADDRESS(2,-1,3,FALSE)")]
        [TestCase("ADDRESS(1048577,1,1,FALSE)")]
        [TestCase("ADDRESS(1,16385,1,FALSE)")]
        [TestCase("ADDRESS(1048576,1,4,FALSE)")]
        [TestCase("ADDRESS(1,16384,4,FALSE)")]
        [TestCase("ADDRESS(-1048576,1,4,FALSE)")]
        [TestCase("ADDRESS(1,-16384,4,FALSE)")]
        public void TestR1C1StyleOutOfRange(string formulaText)
        {
            HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);

            ConfirmValueError(new HSSFFormulaEvaluator(wb), cell, formulaText);
        }

        [TestCase("ADDRESS(2,0,2,FALSE)", "R2C")]
        [TestCase("ADDRESS(2,-3,2,FALSE)", "R2C[-3]")]
        [TestCase("ADDRESS(0,3,3,FALSE)", "RC3")]
        [TestCase("ADDRESS(-2,3,3,FALSE)", "R[-2]C3")]
        [TestCase("ADDRESS(0,0,4,FALSE)", "RC")]
        [TestCase("ADDRESS(-2,-3,4,FALSE)", "R[-2]C[-3]")]
        [TestCase("ADDRESS(1048576,16384,1,FALSE)", "R1048576C16384")]
        [TestCase("ADDRESS(1048575,16383,4,FALSE)", "R[1048575]C[16383]")]
        [TestCase("ADDRESS(-1048575,-16383,4,FALSE)", "R[-1048575]C[-16383]")]
        public void TestR1C1StyleLimits(string formulaText, string expectedResult)
        {
            HSSFWorkbook wb = new HSSFWorkbook();
            ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);

            ConfirmResult(new HSSFFormulaEvaluator(wb), cell, formulaText, expectedResult);
        }

        private static void ConfirmValueError(HSSFFormulaEvaluator fe, ICell cell, string formulaText)
        {
            cell.CellFormula = formulaText;
            fe.NotifyUpdateCell(cell);
            CellValue result = fe.Evaluate(cell);
            ClassicAssert.AreEqual(CellType.Error, result.CellType);
            ClassicAssert.AreEqual(FormulaError.VALUE.Code, result.ErrorValue);
        }

        private static void ConfirmResult(HSSFFormulaEvaluator fe, ICell cell, String formulaText,
                                          String expectedResult)
        {
            cell.CellFormula=(formulaText);
            fe.NotifyUpdateCell(cell);
            CellValue result = fe.Evaluate(cell);
            ClassicAssert.AreEqual(result.CellType, CellType.String);
            ClassicAssert.AreEqual(expectedResult, result.StringValue);
        }
    }

}
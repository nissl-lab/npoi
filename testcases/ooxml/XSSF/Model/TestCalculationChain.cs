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

using NPOI.XSSF.UserModel;
using NUnit.Framework;using NUnit.Framework.Legacy;
using NPOI.SS.UserModel;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.XSSF;
using NPOI.XSSF.Model;

namespace TestCases.XSSF.Model
{

    [TestFixture]
    public class TestCalculationChain
    {
        [Test]
        public void Test46535()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("46535.xlsx");

            CalculationChain chain = wb.GetCalculationChain();
            //the bean holding the reference to the formula to be deleted
            CT_CalcCell c = chain.GetCTCalcChain().GetCArray(0);
            int cnt = chain.GetCTCalcChain().c.Count;
            ClassicAssert.AreEqual(10, c.i);
            ClassicAssert.AreEqual("E1", c.r);

            ISheet sheet = wb.GetSheet("Test");
            ICell cell = sheet.GetRow(0).GetCell(4);

            ClassicAssert.AreEqual(CellType.Formula, cell.CellType);
            cell.SetCellFormula(null);

            //the count of items is less by one
            c = chain.GetCTCalcChain().GetCArray(0);
            int cnt2 = chain.GetCTCalcChain().c.Count;
            ClassicAssert.AreEqual(cnt - 1, cnt2);
            //the first item in the calculation chain is the former second one
            ClassicAssert.AreEqual(10, c.i);
            ClassicAssert.AreEqual("C1", c.r);

            ClassicAssert.AreEqual(CellType.String, cell.CellType);
            cell.SetCellValue("ABC");
            ClassicAssert.AreEqual(CellType.String, cell.CellType);
        }

        [Test]
        public void RemoveAllFormulas()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("TwoFunctions.xlsx");

            CalculationChain chain = wb.GetCalculationChain();
            //the bean holding the reference to the formula to be deleted
            CT_CalcCell c = chain.GetCTCalcChain().GetCArray(0);
            int cnt = chain.GetCTCalcChain().c.Count;
            ClassicAssert.AreEqual(1, c.i);
            ClassicAssert.AreEqual("A5", c.r);
            ClassicAssert.AreEqual(2, cnt);

            ISheet sheet = wb.GetSheet("Sheet1");
            ICell cell = sheet.GetRow(4).GetCell(0);

            ClassicAssert.AreEqual(CellType.Formula, cell.CellType);
            cell.SetCellFormula(null);

            //the count of items is less by one
            c = chain.GetCTCalcChain().GetCArray(0);
            int cnt2 = chain.GetCTCalcChain().c.Count;
            ClassicAssert.AreEqual(cnt - 1, cnt2);
            //the first item in the calculation chain is the former second one
            ClassicAssert.AreEqual(1, c.i);
            ClassicAssert.AreEqual("A4", c.r);
            ClassicAssert.AreEqual(1, cnt2);

            //remove final formula from spread sheet
            ICell cell2 = sheet.GetRow(3).GetCell(0);
            ClassicAssert.AreEqual(CellType.Formula, cell2.CellType);
            cell2.SetCellFormula(null);

            //the count of items within the chain should be 0
            int cnt3 = chain.GetCTCalcChain().c.Count;
            ClassicAssert.AreEqual(0, cnt3);
        }

        [Test]
        public void ShiftRowsRemovesOnlyShiftedCells()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("TwoFunctions.xlsx");
            CT_CalcChain chain = wb.GetCalculationChain().GetCTCalcChain();
            chain.c[1].iSpecified = false;
            chain.AddC(new CT_CalcCell { i = 2, iSpecified = true, r = "A5" });

            wb.GetSheet("Sheet1").ShiftRows(4, 4, 1);

            ClassicAssert.AreEqual(2, chain.c.Count);
            ClassicAssert.AreEqual("A4", chain.c[0].r);
            ClassicAssert.AreEqual(1, chain.c[0].i);
            ClassicAssert.IsTrue(chain.c[0].iSpecified);
            ClassicAssert.AreEqual("A5", chain.c[1].r);
            ClassicAssert.AreEqual(2, chain.c[1].i);
        }

        [Test]
        public void ShiftColumnsRemovesOnlyShiftedCells()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("TwoFunctions.xlsx");
            CT_CalcChain chain = wb.GetCalculationChain().GetCTCalcChain();
            chain.AddC(new CT_CalcCell { i = 2, iSpecified = true, r = "A5" });

            ((XSSFSheet) wb.GetSheet("Sheet1")).ShiftColumns(0, 0, 1);

            ClassicAssert.AreEqual(1, chain.c.Count);
            ClassicAssert.AreEqual("A5", chain.c[0].r);
            ClassicAssert.AreEqual(2, chain.c[0].i);
        }
    }
}
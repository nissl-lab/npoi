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

namespace TestCases.SS.Format
{
    using NPOI.HSSF.UserModel;
    using NPOI.SS.Format;
    using NPOI.SS.UserModel;
    using NPOI.SS.Util;
    using NPOI.Util;
    using NUnit.Framework;
    using NUnit.Framework.Legacy;
    using SkiaSharp;
    using System;
    using System.Text.RegularExpressions;
    using System.Threading;

    [TestFixture]
    [SetCulture("en-US")]
    public class TestCellFormat
    {
        private static string _255_POUND_SIGNS = new string('#', 255);

        [SetUp]
        public void SetUp()
        {
            LocaleUtil.SetUserLocale(Thread.CurrentThread.CurrentCulture);
        }

        [Test]
        public void TestSome()
        {
            CellFormat fmt = CellFormat.GetInstance(
                    "\"$\"#,##0.00_);[Red]\\(\"$\"#,##0.00\\)");
            fmt.Apply(1.1);
        }

        [Test]
        public void TestPositiveFormatHasOnePart()
        {
            CellFormat fmt = CellFormat.GetInstance("0.00");
            CellFormatResult result = fmt.Apply(12.345);
            ClassicAssert.AreEqual("12.35", result.Text);
        }

        [Test]
        public void TestNegativeFormatHasOnePart()
        {
            CellFormat fmt = CellFormat.GetInstance("0.00");
            CellFormatResult result = fmt.Apply(-12.345);
            ClassicAssert.AreEqual("-12.35", result.Text);
        }

        [Test]
        public void TestZeroFormatHasOnePart()
        {
            CellFormat fmt = CellFormat.GetInstance("0.00");
            CellFormatResult result = fmt.Apply(0.0);
            ClassicAssert.AreEqual("0.00", result.Text);
        }

        [Test]
        public void TestPositiveFormatHasPosAndNegParts()
        {
            CellFormat fmt = CellFormat.GetInstance("0.00;-0.00");
            CellFormatResult result = fmt.Apply(12.345);
            ClassicAssert.AreEqual("12.35", result.Text);
        }

        [Test]
        public void TestNegativeFormatHasPosAndNegParts()
        {
            CellFormat fmt = CellFormat.GetInstance("0.00;-0.00");
            CellFormatResult result = fmt.Apply(-12.345);
            ClassicAssert.AreEqual("-12.35", result.Text);
        }

        [Test]
        public void TestNegativeFormatHasPosAndNegParts2()
        {
            CellFormat fmt = CellFormat.GetInstance("0.00;(0.00)");
            CellFormatResult result = fmt.Apply(-12.345);
            ClassicAssert.AreEqual("(12.35)", result.Text);
        }

        [Test]
        public void TestZeroFormatHasPosAndNegParts()
        {
            CellFormat fmt = CellFormat.GetInstance("0.00;-0.00");
            CellFormatResult result = fmt.Apply(0.0);
            ClassicAssert.AreEqual("0.00", result.Text);
        }

        [Test]
        public void TestFormatWithThreeSections()
        {
            CellFormat fmt = CellFormat.GetInstance("0.00;-0.00;-");

            ClassicAssert.AreEqual("12.35", fmt.Apply(12.345).Text);
            ClassicAssert.AreEqual("-12.35", fmt.Apply(-12.345).Text);
            ClassicAssert.AreEqual("-", fmt.Apply(0.0).Text);
            ClassicAssert.AreEqual("abc", fmt.Apply("abc").Text);
        }

        [Test]
        public void TestFormatWithFourSections()
        {
            CellFormat fmt = CellFormat.GetInstance("0.00;-0.00;-; @ ");

            ClassicAssert.AreEqual("12.35", fmt.Apply(12.345).Text);
            ClassicAssert.AreEqual("-12.35", fmt.Apply(-12.345).Text);
            ClassicAssert.AreEqual("-", fmt.Apply(0.0).Text);
            ClassicAssert.AreEqual(" abc ", fmt.Apply("abc").Text);
        }

        [Test]
        public void TestApplyCellForGeneralFormat()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell0 = row.CreateCell(0);
            ICell cell1 = row.CreateCell(1);
            ICell cell2 = row.CreateCell(2);
            ICell cell3 = row.CreateCell(3);
            ICell cell4 = row.CreateCell(4);

            CellFormat cf = CellFormat.GetInstance("General");

            // case Cell.CELL_TYPE_BLANK
            CellFormatResult result0 = cf.Apply(cell0);
            ClassicAssert.AreEqual(string.Empty, result0.Text);

            // case Cell.CELL_TYPE_BOOLEAN
            cell1.SetCellValue(true);
            CellFormatResult result1 = cf.Apply(cell1);
            ClassicAssert.AreEqual("TRUE", result1.Text);

            // case Cell.CELL_TYPE_NUMERIC
            cell2.SetCellValue(1.23);
            CellFormatResult result2 = cf.Apply(cell2);
            ClassicAssert.AreEqual("1.23", result2.Text);

            cell3.SetCellValue(123.0);
            CellFormatResult result3 = cf.Apply(cell3);
            ClassicAssert.AreEqual("123", result3.Text);

            // case Cell.CELL_TYPE_STRING
            cell4.SetCellValue("abc");
            CellFormatResult result4 = cf.Apply(cell4);
            ClassicAssert.AreEqual("abc", result4.Text);

            wb.Close();
        }

        [Test]
        public void TestApplyCellForAtFormat()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell0 = row.CreateCell(0);
            ICell cell1 = row.CreateCell(1);
            ICell cell2 = row.CreateCell(2);
            ICell cell3 = row.CreateCell(3);
            ICell cell4 = row.CreateCell(4);

            CellFormat cf = CellFormat.GetInstance("@");

            // case Cell.CELL_TYPE_BLANK
            CellFormatResult result0 = cf.Apply(cell0);
            ClassicAssert.AreEqual(string.Empty, result0.Text);

            // case Cell.CELL_TYPE_BOOLEAN
            cell1.SetCellValue(true);
            CellFormatResult result1 = cf.Apply(cell1);
            ClassicAssert.AreEqual("TRUE", result1.Text);

            // case Cell.CELL_TYPE_NUMERIC
            cell2.SetCellValue(1.23);
            CellFormatResult result2 = cf.Apply(cell2);
            ClassicAssert.AreEqual("1.23", result2.Text);

            cell3.SetCellValue(123.0);
            CellFormatResult result3 = cf.Apply(cell3);
            ClassicAssert.AreEqual("123", result3.Text);

            // case Cell.CELL_TYPE_STRING
            cell4.SetCellValue("abc");
            CellFormatResult result4 = cf.Apply(cell4);
            ClassicAssert.AreEqual("abc", result4.Text);

            wb.Close();
        }

        [Test]
        public void TestApplyCellForDateFormat()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell0 = row.CreateCell(0);
            ICell cell1 = row.CreateCell(1);

            CellFormat cf = CellFormat.GetInstance("dd/mm/yyyy");

            cell0.SetCellValue(10);
            CellFormatResult result0 = cf.Apply(cell0);
            ClassicAssert.AreEqual("10/01/1900", result0.Text);

            cell1.SetCellValue(-1);
            CellFormatResult result1 = cf.Apply(cell1);
            ClassicAssert.AreEqual(_255_POUND_SIGNS, result1.Text);

            wb.Close();
        }

        [Test]
        public void TestApplyCellForTimeFormat()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);

            CellFormat cf = CellFormat.GetInstance("hh:mm");

            cell.SetCellValue(DateUtil.ConvertTime("03:04:05"));
            CellFormatResult result = cf.Apply(cell);
            ClassicAssert.AreEqual("03:04", result.Text);

            wb.Close();
        }

        [Test]
        public void TestApplyCellForDateFormatAndNegativeFormat()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell0 = row.CreateCell(0);
            ICell cell1 = row.CreateCell(1);

            CellFormat cf = CellFormat.GetInstance("dd/mm/yyyy;(0)");

            cell0.SetCellValue(10);
            CellFormatResult result0 = cf.Apply(cell0);
            ClassicAssert.AreEqual("10/01/1900", result0.Text);

            cell1.SetCellValue(-1);
            CellFormatResult result1 = cf.Apply(cell1);
            ClassicAssert.AreEqual("(1)", result1.Text);

            wb.Close();
        }

        [Test]
        public void TestApplyFormatHasOnePartAndPartHasCondition()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);

            CellFormat cf = CellFormat.GetInstance("[>=100]0.00");

            cell.SetCellValue(100);
            ClassicAssert.AreEqual("100.00", cf.Apply(cell).Text);

            cell.SetCellValue(10);
            ClassicAssert.AreEqual("10", cf.Apply(cell).Text);

            cell.SetCellValue(0.123456789012345);
            ClassicAssert.AreEqual("0.123456789", cf.Apply(cell).Text);

            cell.SetCellValue(0);
            ClassicAssert.AreEqual("0", cf.Apply(cell).Text);

            cell.SetCellValue("abc");
            ClassicAssert.AreEqual("abc", cf.Apply(cell).Text);

            wb.Close();
        }

        [Test]
        public void TestApplyFormatHasTwoPartsFirstHasCondition()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);

            CellFormat cf = CellFormat.GetInstance("[>=100]0.00;0.000");

            cell.SetCellValue(100);
            ClassicAssert.AreEqual("100.00", cf.Apply(cell).Text);

            cell.SetCellValue(10);
            ClassicAssert.AreEqual("10.000", cf.Apply(cell).Text);

            cell.SetCellValue(0.123456789012345);
            ClassicAssert.AreEqual("0.123", cf.Apply(cell).Text);

            cell.SetCellValue(0);
            ClassicAssert.AreEqual("0.000", cf.Apply(cell).Text);

            cell.SetCellValue(-10);
            ClassicAssert.AreEqual("-10.000", cf.Apply(cell).Text);

            cell.SetCellValue("abc");
            ClassicAssert.AreEqual("abc", cf.Apply(cell).Text);

            cell.SetCellValue("TRUE");
            ClassicAssert.AreEqual("TRUE", cf.Apply(cell).Text);

            wb.Close();
        }

        [Test]
        public void TestApplyFormatHasTwoPartsBothHaveCondition()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);

            CellFormat cf = CellFormat.GetInstance("[>=100]0.00;[>=10]0.000");

            cell.SetCellValue(100);
            ClassicAssert.AreEqual("100.00", cf.Apply(cell).Text);

            cell.SetCellValue(10);
            ClassicAssert.AreEqual("10.000", cf.Apply(cell).Text);

            cell.SetCellValue(0);
            ClassicAssert.AreEqual(_255_POUND_SIGNS, cf.Apply(cell).Text);

            cell.SetCellValue(-0.123456789012345);
            ClassicAssert.AreEqual(_255_POUND_SIGNS, cf.Apply(cell).Text);

            cell.SetCellValue(-10);
            ClassicAssert.AreEqual(_255_POUND_SIGNS, cf.Apply(cell).Text);

            cell.SetCellValue("abc");
            ClassicAssert.AreEqual("abc", cf.Apply(cell).Text);

            wb.Close();
        }

        [Test]
        public void TestApplyFormatHasThreePartsFirstHasCondition()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);

            CellFormat cf = CellFormat.GetInstance("[>=100]0.00;0.000;0.0000");

            cell.SetCellValue(100);
            ClassicAssert.AreEqual("100.00", cf.Apply(cell).Text);

            cell.SetCellValue(10);
            ClassicAssert.AreEqual("10.0000", cf.Apply(cell).Text);

            cell.SetCellValue(0.123456789012345);
            ClassicAssert.AreEqual("0.1235", cf.Apply(cell).Text);

            cell.SetCellValue(0);
            ClassicAssert.AreEqual("0.0000", cf.Apply(cell).Text);

            // Second format part ('0.000') is used for negative numbers
            // so result does not have a minus sign
            cell.SetCellValue(-10);
            ClassicAssert.AreEqual("10.000", cf.Apply(cell).Text);

            cell.SetCellValue("abc");
            ClassicAssert.AreEqual("abc", cf.Apply(cell).Text);

            wb.Close();
        }

        [Test]
        public void TestApplyFormatHasThreePartsFirstTwoHaveCondition()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);

            CellFormat cf = CellFormat.GetInstance("[>=100]0.00;[>=10]0.000;0.0000");

            cell.SetCellValue(100);
            ClassicAssert.AreEqual("100.00", cf.Apply(cell).Text);

            cell.SetCellValue(10);
            ClassicAssert.AreEqual("10.000", cf.Apply(cell).Text);

            cell.SetCellValue(0);
            ClassicAssert.AreEqual("0.0000", cf.Apply(cell).Text);

            cell.SetCellValue(-10);
            ClassicAssert.AreEqual("-10.0000", cf.Apply(cell).Text);

            cell.SetCellValue("abc");
            ClassicAssert.AreEqual("abc", cf.Apply(cell).Text);

            wb.Close();
        }

        [Test]
        public void TestApplyFormatHasThreePartsFirstIsDateFirstTwoHaveCondition()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);

            CellFormat cf = CellFormat.GetInstance("[>=100]0.00;[>=10]dd/mm/yyyy;0.0");

            cell.SetCellValue(100);
            ClassicAssert.AreEqual("100.00", cf.Apply(cell).Text);

            cell.SetCellValue(10);
            ClassicAssert.AreEqual("10/01/1900", cf.Apply(cell).Text);

            cell.SetCellValue(0);
            ClassicAssert.AreEqual("0.0", cf.Apply(cell).Text);

            cell.SetCellValue(-10);
            ClassicAssert.AreEqual("-10.0", cf.Apply(cell).Text);

            cell.SetCellValue("abc");
            ClassicAssert.AreEqual("abc", cf.Apply(cell).Text);

            wb.Close();
        }

        [Test]
        public void TestApplyFormatHasTwoPartsFirstHasConditionSecondIsGeneral()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);

            CellFormat cf = CellFormat.GetInstance("[>=100]0.00;General");

            cell.SetCellValue(100);
            ClassicAssert.AreEqual("100.00", cf.Apply(cell).Text);

            cell.SetCellValue(10);
            ClassicAssert.AreEqual("10", cf.Apply(cell).Text);

            cell.SetCellValue(0);
            ClassicAssert.AreEqual("0", cf.Apply(cell).Text);

            cell.SetCellValue(-10);
            ClassicAssert.AreEqual("-10", cf.Apply(cell).Text);

            cell.SetCellValue("abc");
            ClassicAssert.AreEqual("abc", cf.Apply(cell).Text);

            wb.Close();
        }

        [Test]
        public void TestApplyFormatHasThreePartsFirstTwoHaveConditionThirdIsGeneral()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);

            CellFormat cf = CellFormat.GetInstance("[>=100]0.00;[>=10]0.000;General");

            cell.SetCellValue(100);
            ClassicAssert.AreEqual("100.00", cf.Apply(cell).Text);

            cell.SetCellValue(10);
            ClassicAssert.AreEqual("10.000", cf.Apply(cell).Text);

            cell.SetCellValue(0);
            ClassicAssert.AreEqual("0", cf.Apply(cell).Text);

            cell.SetCellValue(-10);
            ClassicAssert.AreEqual("-10", cf.Apply(cell).Text);

            cell.SetCellValue("abc");
            ClassicAssert.AreEqual("abc", cf.Apply(cell).Text);

            wb.Close();
        }

        [Test]
        public void TestApplyFormatHasFourPartsFirstHasCondition()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);

            CellFormat cf = CellFormat.GetInstance("[>=100]0.00;0.000;0.0000;~~@~~");

            cell.SetCellValue(100);
            ClassicAssert.AreEqual("100.00", cf.Apply(cell).Text);

            cell.SetCellValue(10);
            ClassicAssert.AreEqual("10.0000", cf.Apply(cell).Text);

            cell.SetCellValue(0.123456789012345);
            ClassicAssert.AreEqual("0.1235", cf.Apply(cell).Text);

            cell.SetCellValue(0);
            ClassicAssert.AreEqual("0.0000", cf.Apply(cell).Text);

            // Second format part ('0.000') is used for negative numbers
            // so result does not have a minus sign
            cell.SetCellValue(-10);
            ClassicAssert.AreEqual("10.000", cf.Apply(cell).Text);

            cell.SetCellValue("abc");
            ClassicAssert.AreEqual("~~abc~~", cf.Apply(cell).Text);

            wb.Close();
        }

        [Test]
        public void TestApplyFormatHasFourPartsSecondHasCondition()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);

            CellFormat cf = CellFormat.GetInstance("0.00;[>=100]0.000;0.0000;~~@~~");

            cell.SetCellValue(100);
            ClassicAssert.AreEqual("100.00", cf.Apply(cell).Text);

            cell.SetCellValue(10);
            ClassicAssert.AreEqual("10.00", cf.Apply(cell).Text);

            cell.SetCellValue(0.123456789012345);
            ClassicAssert.AreEqual("0.12", cf.Apply(cell).Text);

            cell.SetCellValue(0);
            ClassicAssert.AreEqual("0.0000", cf.Apply(cell).Text);

            cell.SetCellValue(-10);
            ClassicAssert.AreEqual("-10.0000", cf.Apply(cell).Text);

            cell.SetCellValue("abc");
            ClassicAssert.AreEqual("~~abc~~", cf.Apply(cell).Text);

            cell.SetCellValue(true);
            ClassicAssert.AreEqual("~~TRUE~~", cf.Apply(cell).Text);

            wb.Close();
        }

        [Test]
        public void TestApplyFormatHasFourPartsFirstTwoHaveCondition()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);

            CellFormat cf = CellFormat.GetInstance("[>=100]0.00;[>=10]0.000;0.0000;~~@~~");

            cell.SetCellValue(100);
            ClassicAssert.AreEqual("100.00", cf.Apply(cell).Text);

            cell.SetCellValue(10);
            ClassicAssert.AreEqual("10.000", cf.Apply(cell).Text);

            cell.SetCellValue(0);
            ClassicAssert.AreEqual("0.0000", cf.Apply(cell).Text);

            cell.SetCellValue(-10);
            ClassicAssert.AreEqual("-10.0000", cf.Apply(cell).Text);

            cell.SetCellValue("abc");
            ClassicAssert.AreEqual("~~abc~~", cf.Apply(cell).Text);

            cell.SetCellValue(true);
            ClassicAssert.AreEqual("~~TRUE~~", cf.Apply(cell).Text);

            wb.Close();
        }

        /*
         * Test apply(Object value) with a number as parameter
         */
        [Test]
        public void TestApplyObjectNumber()
        {
            CellFormat cf1 = CellFormat.GetInstance("0.000");

            ClassicAssert.AreEqual("1.235", cf1.Apply(1.2345).Text);
            ClassicAssert.AreEqual("-1.235", cf1.Apply(-1.2345).Text);

            CellFormat cf2 = CellFormat.GetInstance("0.000;(0.000)");

            ClassicAssert.AreEqual("1.235", cf2.Apply(1.2345).Text);
            ClassicAssert.AreEqual("(1.235)", cf2.Apply(-1.2345).Text);

            CellFormat cf3 = CellFormat.GetInstance("[>1]0.000;0.0000");

            ClassicAssert.AreEqual("1.235", cf3.Apply(1.2345).Text);
            ClassicAssert.AreEqual("-1.2345", cf3.Apply(-1.2345).Text);

            CellFormat cf4 = CellFormat.GetInstance("0.000;[>1]0.0000");

            ClassicAssert.AreEqual("1.235", cf4.Apply(1.2345).Text);
            ClassicAssert.AreEqual(_255_POUND_SIGNS, cf4.Apply(-1.2345).Text);
        }

        /*
         * Test apply(Object value) with a Date as parameter
         */
        [Test]
        public void TestApplyObjectDate()
        {
            CellFormat cf1 = CellFormat.GetInstance("m/d/yyyy");
            DateTime date1 = new SimpleDateFormat("M/d/y").Parse("01/11/2012");
            //ClassicAssert.AreEqual("1/11/2012", cf1.Apply(date1).Text);
        }

        [Test]
        public void TestApplyCellForDateFormatWithConditions()
        {
            // Create a workbook, IRow and ICell to test with
            IWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            IRow row = sheet.CreateRow(0);
            ICell cell = row.CreateCell(0);

            CellFormat cf = CellFormat.GetInstance("[<1]hh:mm:ss AM/PM;[>=1]dd/mm/yyyy hh:mm:ss AM/PM;General");

            cell.SetCellValue(0.5);
            ClassicAssert.AreEqual("12:00:00 PM", cf.Apply(cell).Text);

            cell.SetCellValue(1.5);
            ClassicAssert.AreEqual("01/01/1900 12:00:00 PM", cf.Apply(cell).Text);

            cell.SetCellValue(-1);
            ClassicAssert.AreEqual(_255_POUND_SIGNS, cf.Apply(cell).Text);

            wb.Close();
        }

        /*
         * Test apply(Object value) with a String as parameter
         */
        [Test]
        public void TestApplyObjectString()
        {
            CellFormat cf = CellFormat.GetInstance("0.00");

            ClassicAssert.AreEqual("abc", cf.Apply("abc").Text);
        }

        /*
         * Test apply(Object value) with a Boolean as parameter
         */
        [Test]
        public void TestApplyObjectBoolean()
        {
            CellFormat cf1 = CellFormat.GetInstance("0");
            CellFormat cf2 = CellFormat.GetInstance("General");
            CellFormat cf3 = CellFormat.GetInstance("@");

            ClassicAssert.AreEqual("TRUE", cf1.Apply(true).Text);
            ClassicAssert.AreEqual("FALSE", cf2.Apply(false).Text);
            ClassicAssert.AreEqual("TRUE", cf3.Apply(true).Text);
        }
        [Test]
        public void TestSimpleFractionFormat()
        {
            CellFormat cf1 = CellFormat.GetInstance("# ?/?");
            // Create a workbook, row and cell to test with
            IWorkbook wb = new HSSFWorkbook();

            try
            {
                ISheet sheet = wb.CreateSheet();
                IRow row = sheet.CreateRow(0);
                ICell cell = row.CreateCell(0);
                cell.SetCellValue(123456.6);
                //System.out.println(cf1.apply(cell).text);
                ClassicAssert.AreEqual("123456 3/5", cf1.Apply(cell).Text);
            }
            finally
            {
                wb.Close();
            }
        }

        [Test]
        public void TestAccountingFormats()
        {
            char pound = '\u00A3';
            char euro = '\u20AC';

            // Accounting -> 0 decimal places, default currency symbol
            String formatDft = "_-\"$\"* #,##0_-;\\-\"$\"* #,##0_-;_-\"$\"* \"-\"_-;_-@_-";
            // Accounting -> 0 decimal places, US currency symbol
            String formatUS = "_-[$$-409]* #,##0_ ;_-[$$-409]* -#,##0 ;_-[$$-409]* \"-\"_-;_-@_-";
            // Accounting -> 0 decimal places, UK currency symbol
            String formatUK = "_-[$" + pound + "-809]* #,##0_-;\\-[$" + pound + "-809]* #,##0_-;_-[$" + pound + "-809]* \"-\"??_-;_-@_-";
            // French style accounting, euro sign comes after not before
            String formatFR = "_-#,##0* [$" + euro + "-40C]_-;\\-#,##0* [$" + euro + "-40C]_-;_-\"-\"??* [$" + euro + "-40C] _-;_-@_-";

            // Has +ve, -ve and zero rules
            CellFormat cfDft = CellFormat.GetInstance(formatDft);
            CellFormat cfUS = CellFormat.GetInstance(formatUS);
            CellFormat cfUK = CellFormat.GetInstance(formatUK);
            CellFormat cfFR = CellFormat.GetInstance(formatFR);

            // For +ve numbers, should be Space + currency symbol + spaces + whole number with commas + space
            // (Except French, which is mostly reversed...)
            ClassicAssert.AreEqual(" $   12 ", cfDft.Apply((12.33)).Text);
            ClassicAssert.AreEqual(" $   12 ", cfDft.Apply((12.33)).Text);
            ClassicAssert.AreEqual(" $   12 ", cfUS.Apply((12.33)).Text);
            ClassicAssert.AreEqual(" " + pound + "   12 ", cfUK.Apply((12.33)).Text);
            ClassicAssert.AreEqual(" 12   " + euro + " ", cfFR.Apply((12.33)).Text);

            ClassicAssert.AreEqual(" $   16,789 ", cfDft.Apply((16789.2)).Text);
            ClassicAssert.AreEqual(" $   16,789 ", cfUS.Apply((16789.2)).Text);
            ClassicAssert.AreEqual(" " + pound + "   16,789 ", cfUK.Apply((16789.2)).Text);
            ClassicAssert.AreEqual(" 16,789   " + euro + " ", cfFR.Apply((16789.2)).Text);

            // For -ve numbers, gets a bit more complicated...
            ClassicAssert.AreEqual("-$   12 ", cfDft.Apply((-12.33)).Text);
            ClassicAssert.AreEqual(" $   -12 ", cfUS.Apply((-12.33)).Text);
            ClassicAssert.AreEqual("-" + pound + "   12 ", cfUK.Apply((-12.33)).Text);
            ClassicAssert.AreEqual("-12   " + euro + " ", cfFR.Apply((-12.33)).Text);

            ClassicAssert.AreEqual("-$   16,789 ", cfDft.Apply((-16789.2)).Text);
            ClassicAssert.AreEqual(" $   -16,789 ", cfUS.Apply((-16789.2)).Text);
            ClassicAssert.AreEqual("-" + pound + "   16,789 ", cfUK.Apply((-16789.2)).Text);
            ClassicAssert.AreEqual("-16,789   " + euro + " ", cfFR.Apply((-16789.2)).Text);

            // For zero, should be Space + currency symbol + spaces + Minus + spaces
            ClassicAssert.AreEqual(" $   - ", cfDft.Apply((0)).Text);
            // TODO Fix the exception this incorrectly triggers
            //ClassicAssert.AreEqual(" $   - ",  cfUS.Apply((0)).Text);
            // "-"?? is the minus and a space for each '?' (POI bug 62242)
            ClassicAssert.AreEqual(" " + pound + "   -   ", cfUK.Apply((0)).Text);
            ClassicAssert.AreEqual(" -     " + euro + "  ", cfFR.Apply((0)).Text);
        }

        /**
         * POI bug 62242: for an integer part of zero '?' shows a space and '#' shows nothing, only '0' shows the 0
         */
        [TestCase("_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * \"-\"??_ ;_ @_", 0, "    -   ")]
        [TestCase("_-[$\u00A3-809]* \"-\"??_-", 0, " \u00A3   -   ")]
        [TestCase("_-[$\u00A3-809]* \"-\"??_-a", 0, " \u00A3   -   a")]
        [TestCase("??", 0, "  ")]
        [TestCase("??", 5, " 5")]
        [TestCase("?,???", 0, "     ")]
        [TestCase("?,???", 1000, "1,000")]
        [TestCase("?.??", 0.5, " .5 ")]
        [TestCase("#", 0, "")]
        [TestCase("#,###", 0, "")]
        [TestCase("#.00", 0.5, ".50")]
        [TestCase("0", 0, "0")]
        [TestCase("0.00", 0.5, "0.50")]
        // fractions show the 0
        [TestCase("# ?/?", 0, "0    ")]
        [TestCase("?/?", 0, "0/1")]
        public void TestIntegerPartOfZero(string format, double value, string expected)
        {
            ClassicAssert.AreEqual(expected, CellFormat.GetInstance(format).Apply(value).Text);
        }

        /**
         * A value that does not meet the condition of a format part is shown without the format
         */
        [TestCase(0, "0")]
        [TestCase(0.5, "0.5")]
        [TestCase(-3, "-3")]
        public void TestValueOutsideTheCondition(double value, string expected)
        {
            CellFormatResult result = new CellFormatPart("[>5]0.00").Apply(value);

            ClassicAssert.IsFalse(result.Applies);
            ClassicAssert.AreEqual(expected, result.Text);
        }

        [Test]
        public void TestThreePartComplexFormat1()
        {
            // verify a rather complex format found e.g. in http://wahl.land-oberoesterreich.gv.at/Downloads/bp10.xls
            CellFormatPart posPart = new CellFormatPart("[$-F400]h:mm:ss\\ AM/PM");
            ClassicAssert.IsNotNull(posPart);
            DateTime baseTime = new DateTime(1970, 1, 1, 0, 0, 0);
            double exceldata = DateUtil.GetExcelDate(baseTime.AddMilliseconds(12345));
            //format part 'h', means hour, using a 12-hour clock from 1 to 12.(in excel and .net framework)
            //so the excepted value should be 12:00:12 AM
            ClassicAssert.AreEqual("12:00:12 AM", posPart.Apply(baseTime.AddMilliseconds(12345)).Text);

            CellFormatPart negPart = new CellFormatPart("[$-F40]h:mm:ss\\ AM/PM");
            ClassicAssert.IsNotNull(negPart);
            ClassicAssert.AreEqual("12:00:12 AM", posPart.Apply(baseTime.AddMilliseconds(12345)).Text);
            //ClassicAssert.IsNotNull(new CellFormatPart("_-* \"\"??_-;_-@_-"));

            CellFormat instance = CellFormat.GetInstance("[$-F400]h:mm:ss\\ AM/PM;[$-F40]h:mm:ss\\ AM/PM;_-* \"\"??_-;_-@_-");
            ClassicAssert.IsNotNull(instance);
            ClassicAssert.AreEqual("12:00:12 AM", instance.Apply(baseTime.AddMilliseconds(12345)).Text);
        }

        [Test]
        public void TestThreePartComplexFormat2()
        {
            // verify a rather complex format found e.g. in http://wahl.land-oberoesterreich.gv.at/Downloads/bp10.xls
            CellFormatPart posPart = new CellFormatPart("dd/mm/yyyy");
            ClassicAssert.IsNotNull(posPart);
            DateTime baseTime = new DateTime(1970, 1, 1);
            ClassicAssert.AreEqual("01/01/1970", posPart.Apply(baseTime.AddMilliseconds(12345)).Text);

            CellFormatPart negPart = new CellFormatPart("dd/mm/yyyy");
            ClassicAssert.IsNotNull(negPart);
            ClassicAssert.AreEqual("01/01/1970", posPart.Apply(baseTime.AddMilliseconds(12345)).Text);
            //ClassicAssert.IsNotNull(new CellFormatPart("_-* \"\"??_-;_-@_-"));

            CellFormat instance = CellFormat.GetInstance("dd/mm/yyyy;dd/mm/yyyy;_-* \"\"??_-;_-@_-");
            ClassicAssert.IsNotNull(instance);
            ClassicAssert.AreEqual("01/01/1970", instance.Apply(baseTime.AddMilliseconds(12345)).Text);
        }

        [TestCase("[Black]0", 0xFF000000)]
        [TestCase("[white]0", 0xFFFFFFFF)]
        [TestCase("[WHITE]0", 0xFFFFFFFF)]
        [TestCase("[RED]0", 0xFFFF0000)]
        [TestCase("[Green]0", 0xFF00FF00)]
        [TestCase("[Blue]0", 0xFF0000FF)]
        [TestCase("[Yellow]0", 0xFFFFFF00)]
        [TestCase("[Magenta]0", 0xFFFF00FF)]
        [TestCase("[Cyan]0", 0xFF00FFFF)]
        [TestCase("[Color3]0", 0xFFFF0000)]
        [TestCase("[Color 10]0", 0xFF008000)]
        [TestCase("[COLOR 56]0", 0xFF333333)]
        public void TestTextColor(string format, uint expected)
        {
            CellFormatResult result = CellFormat.GetInstance(format).Apply(5);

            ClassicAssert.AreEqual(new SKColor(expected), result.TextColor);
            ClassicAssert.AreEqual("5", result.Text);
        }

        [Test]
        [SetCulture("tr-TR")]
        public void TestPatternsWithTurkishCulture()
        {
            // A Regex takes the casing rules of the culture it is created under, and in tr-TR "I" is not the capital
            // of "i". The static patterns may already exist, so create them again here.
            Regex color = new Regex(CellFormatPart.COLOR_PAT.ToString(), CellFormatPart.COLOR_PAT.Options);
            Regex format = new Regex(CellFormatPart.FORMAT_PAT.ToString(), CellFormatPart.FORMAT_PAT.Options);

            ClassicAssert.IsTrue(color.IsMatch("[WHITE]"));
            ClassicAssert.AreEqual("WHITE", format.Match("[WHITE]0").Groups[1].Value);
        }

        [Test]
        public void TestTextColorOfNegativeNumbers()
        {
            CellFormat format = CellFormat.GetInstance("0;[Red]-0");

            ClassicAssert.AreEqual(SKColor.Empty, format.Apply(5).TextColor);
            ClassicAssert.AreEqual(new SKColor(0xFFFF0000), format.Apply(-5).TextColor);
            ClassicAssert.AreEqual("-5", format.Apply(-5).Text);
        }

        [TestCase(1.5, "1.5")]
        [TestCase(-1.25, "-1.25")]
        [TestCase(100, "100")]
        [TestCase(0, "0")]
        [TestCase(1.5E12, "1.5E+12")]
        [TestCase(1E-10, "1E-10")]
        public void TestGeneralFormatterKeepsTextBeforeTheNumber(double value, string expected)
        {
            CellGeneralFormatter formatter = new CellGeneralFormatter(System.Globalization.CultureInfo.InvariantCulture);
            foreach (string prefix in new string[] { "", "ID:E001:", "E+00", "10.00" })
            {
                System.Text.StringBuilder text = new System.Text.StringBuilder(prefix);
                formatter.FormatValue(text, value);
                ClassicAssert.AreEqual(prefix + expected, text.ToString());
            }
        }

        [Test]
        public void TestTextColorOutsideThePalette()
        {
            ClassicAssert.AreEqual(SKColor.Empty, CellFormat.GetInstance("[Color 57]0").Apply(5).TextColor);
        }
    }
}

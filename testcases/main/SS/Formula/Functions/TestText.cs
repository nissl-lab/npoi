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

    using NPOI.HSSF.UserModel;
    using NPOI.SS.Formula.Eval;
    using NPOI.SS.Formula.Functions;
    using NPOI.SS.UserModel;
    using NPOI.SS.Util;
    using NUnit.Framework;
    using NUnit.Framework.Legacy;
    using System;
    using System.Collections.Generic;
    using System.Globalization;

    /**
     * Test case for TEXT()
     *
     * @author Stephen Wolke (smwolke at geistig.com)
     */
    [TestFixture]
    public class TestText
    {
        private static readonly List<ErrorEval> EXCEL_ERRORS = new List<ErrorEval> {
            ErrorEval.NULL_INTERSECTION,
            ErrorEval.DIV_ZERO,
            ErrorEval.VALUE_INVALID,
            ErrorEval.REF_INVALID,
            ErrorEval.NAME_INVALID,
            ErrorEval.NUM_ERROR,
            ErrorEval.NA
        };

        //private static TextFunction T = null;
        [Test]
        public void TestTextWithStringFirstArg()
        {

            ValueEval strArg = new StringEval("abc");
            ValueEval formatArg = new StringEval("abc");
            ValueEval[] args = { strArg, formatArg };
            ValueEval result = TextFunction.TEXT.Evaluate(args, -1, (short)-1);
            ClassicAssert.AreEqual(strArg.ToString(), result.ToString());
        }

        [Test]
        public void TestTextWithRefEvalStringFirstArg()
        {
            // Simulate a cell reference (RefEval) that resolves to a string cell value,
            // e.g. TEXT(L2, "dd/mm/yyyy") where L2 is a text cell.
            // Previously this incorrectly returned ErrorCode 15 (#VALUE!) because the
            // StringEval check was done before resolving the RefEval.
            System.Threading.Thread.CurrentThread.CurrentCulture =
                System.Globalization.CultureInfo.GetCultureInfo("en-GB");
            ValueEval strArg = new StringEval("07/04/2026");
            ValueEval refArg = new RefEvalImplementation(strArg);
            ValueEval formatArg = new StringEval("dd/mm/yyyy");
            ValueEval[] args = { refArg, formatArg };
            ValueEval result = TextFunction.TEXT.Evaluate(args, -1, (short)-1);
            ClassicAssert.AreEqual(typeof(StringEval), result.GetType());
            ClassicAssert.AreEqual("07/04/2026", ((StringEval)result).StringValue);
        }

        [Test]
        public void TestTextWithDeciamlFormatSecondArg()
        {
            System.Threading.Thread.CurrentThread.CurrentCulture =
                System.Globalization.CultureInfo.CreateSpecificCulture("en-US");
            ValueEval numArg = new NumberEval(321321.321);
            ValueEval formatArg = new StringEval("#,###.00000");
            ValueEval[] args = { numArg, formatArg };
            ValueEval result = TextFunction.TEXT.Evaluate(args, -1, (short)-1);
            //char groupSeparator = new DecimalFormatSymbols(Locale.GetDefault()).GetGroupingSeparator();
            //char decimalSeparator = new DecimalFormatSymbols(Locale.GetDefault()).GetDecimalSeparator();

            NumberFormatInfo fs = CultureInfo.GetCultureInfo("en-US").NumberFormat;
            string groupSeparator = fs.NumberGroupSeparator;
            string decimalSeparator = fs.NumberDecimalSeparator;

            ValueEval testResult = new StringEval("321" + groupSeparator + "321" + decimalSeparator + "32100");
            ClassicAssert.AreEqual(testResult.ToString(), result.ToString());
            numArg = new NumberEval(321.321);
            formatArg = new StringEval("00000.00000");
            args[0] = numArg;
            args[1] = formatArg;
            result = TextFunction.TEXT.Evaluate(args, -1, (short)-1);
            testResult = new StringEval("00321" + decimalSeparator + "32100");
            ClassicAssert.AreEqual(testResult.ToString(), result.ToString());

            formatArg = new StringEval("$#.#");
            args[1] = formatArg;
            result = TextFunction.TEXT.Evaluate(args, -1, (short)-1);
            testResult = new StringEval("$321" + decimalSeparator + "3");
            ClassicAssert.AreEqual(testResult.ToString(), result.ToString());
        }

        [Test]
        public void TestTextWithFractionFormatSecondArg()
        {
            System.Threading.Thread.CurrentThread.CurrentCulture =
                System.Globalization.CultureInfo.CreateSpecificCulture("en-US");

            ValueEval numArg = new NumberEval(321.321);
            ValueEval formatArg = new StringEval("# #/#");
            ValueEval[] args = { numArg, formatArg };
            ValueEval result = TextFunction.TEXT.Evaluate(args, -1, (short)-1);
            ValueEval testResult = new StringEval("321 1/3");
            ClassicAssert.AreEqual(testResult.ToString(), result.ToString());//this bug is caused by DecimalFormat

            formatArg = new StringEval("# #/##");
            args[1] = formatArg;
            result = TextFunction.TEXT.Evaluate(args, -1, (short)-1);
            testResult = new StringEval("321 26/81");
            ClassicAssert.AreEqual(testResult.ToString(), result.ToString());

            formatArg = new StringEval("#/##");
            args[1] = formatArg;
            result = TextFunction.TEXT.Evaluate(args, -1, (short)-1);
            testResult = new StringEval("26027/81");
            ClassicAssert.AreEqual(testResult.ToString(), result.ToString());
        }

        [Test]
        public void TestTextWithDateFormatSecondArg()
        {
            // Test with Java style M=Month
            System.Threading.Thread.CurrentThread.CurrentCulture =
                System.Globalization.CultureInfo.GetCultureInfo("en-US");
            ValueEval numArg = new NumberEval(321.321);
            ValueEval formatArg = new StringEval("dd:MM:yyyy hh:mm:ss");
            ValueEval[] args = { numArg, formatArg };
            ValueEval result = TextFunction.TEXT.Evaluate(args, -1, (short)-1);
            ValueEval testResult = new StringEval("16:11:1900 07:42:14");
            ClassicAssert.AreEqual(testResult.ToString(), result.ToString());

            // Excel also supports "m before h is month"
            formatArg = new StringEval("dd:mm:yyyy hh:mm:ss");
            args[1] = formatArg;
            result = TextFunction.TEXT.Evaluate(args, -1, (short)-1);
            testResult = new StringEval("16:11:1900 07:42:14");
            //ClassicAssert.AreEqual(testResult.ToString(), result.ToString());

            // this line is intended to compute how "November" would look like in the current locale
            String november =
                new SimpleDateFormat("MMMM").Format(new DateTime(2010, 11, 15), CultureInfo.CurrentCulture);

            // Again with Java style
            formatArg = new StringEval("MMMM dd, yyyy");
            args[1] = formatArg;
            //fix error in non-en Culture
            NPOI.SS.Formula.Functions.Text.Formatter = new NPOI.SS.UserModel.DataFormatter(CultureInfo.CurrentCulture);
            result = TextFunction.TEXT.Evaluate(args, -1, (short)-1);
            testResult = new StringEval(november + " 16, 1900");
            ClassicAssert.AreEqual(testResult.ToString(), result.ToString());

            // And Excel style
            formatArg = new StringEval("mmmm dd, yyyy");
            args[1] = formatArg;
            result = TextFunction.TEXT.Evaluate(args, -1, (short)-1);
            testResult = new StringEval(november + " 16, 1900");
            ClassicAssert.AreEqual(testResult.ToString(), result.ToString());
        }

        [Test]
        public void TestTextWithISODateTimeFormatSecondArg()
        {
            System.Threading.Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            Text.Formatter = new DataFormatter(CultureInfo.CurrentCulture);

            ValueEval numArg = new NumberEval(321.321);
            ValueEval formatArg = new StringEval("yyyy-mm-ddThh:MM:ss");
            ValueEval[] args = { numArg, formatArg };
            ValueEval result = TextFunction.TEXT.Evaluate(args, -1, -1);
            ValueEval testResult = new StringEval("1900-11-16T07:42:14");
            ClassicAssert.AreEqual(testResult.ToString(), result.ToString());

            // test milliseconds
            formatArg = new StringEval("yyyy-mm-ddThh:MM:ss.000");
            args[1] = formatArg;
            result = TextFunction.TEXT.Evaluate(args, -1, -1);
            testResult = new StringEval("1900-11-16T07:42:14.400");
            ClassicAssert.AreEqual(testResult.ToString(), result.ToString());
        }

        [Test]
        public void TestTextWithSSNFormatInWorkbook()
        {
            using HSSFWorkbook workbook = new HSSFWorkbook();
            ICell cell = workbook.CreateSheet().CreateRow(0).CreateCell(0);
            cell.CellFormula = "TEXT(123456789,\"000-00-0000\")";

            CellValue value = workbook.GetCreationHelper().CreateFormulaEvaluator().Evaluate(cell);

            ClassicAssert.AreEqual(CellType.String, value.CellType);
            ClassicAssert.AreEqual("123-45-6789", value.StringValue);
        }

        // Test cases from the workbook attached to the bug 67475 which were OK

        [Test]
        public void TestTextVariousValidNumberFormats()
        {
            System.Threading.Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            Text.Formatter = new DataFormatter(CultureInfo.CurrentCulture);

            // negative values: 3 decimals
            AssertText(new NumberEval(-123456.789012345), new StringEval("#0.000"), "-123456.789");
            // no decimals
            AssertText(new NumberEval(-123456.789012345), new StringEval("000000"), "-123457");
            // common format - more digits
            AssertText(new NumberEval(-123456.789012345), new StringEval("00.0000"), "-123456.7890");
            // common format - less digits
            AssertText(new NumberEval(-12.78), new StringEval("00000.000000"), "-00012.780000");
            // half up
            AssertText(new NumberEval(-0.56789012375), new StringEval("#0.0000000000"), "-0.5678901238");
            // half up
            AssertText(new NumberEval(-0.56789012385), new StringEval("#0.0000000000"), "-0.5678901239");
            // positive values: 3 decimals
            AssertText(new NumberEval(123456.789012345), new StringEval("#0.000"), "123456.789");
            // no decimals
            AssertText(new NumberEval(123456.789012345), new StringEval("000000"), "123457");
            // common format - more digits
            AssertText(new NumberEval(123456.789012345), new StringEval("00.0000"), "123456.7890");
            // common format - less digits
            AssertText(new NumberEval(12.78), new StringEval("00000.000000"), "00012.780000");
            // half up
            AssertText(new NumberEval(0.56789012375), new StringEval("#0.0000000000"), "0.5678901238");
            // half up
            AssertText(new NumberEval(0.56789012385), new StringEval("#0.0000000000"), "0.5678901239");
        }

        [Test]
        public void TestTextBlankTreatedAsZero()
        {
            System.Threading.Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            Text.Formatter = new DataFormatter(CultureInfo.CurrentCulture);

            AssertText(BlankEval.instance, new StringEval("#0.000"), "0.000");
        }

        [Test]
        public void TestTextStrangeFormat()
        {
            System.Threading.Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            Text.Formatter = new DataFormatter(CultureInfo.CurrentCulture);

            // number 0
            AssertText(new NumberEval(-123456.789012345), new NumberEval(0), "-123457");
            // negative number with few zeros
            AssertText(new NumberEval(-123456.789012345), new NumberEval(-0.0001), "--123456.7891");
            // format starts with "."
            AssertText(new NumberEval(0.0123), new StringEval(".000"), ".012");
            // one zero negative
            AssertText(new NumberEval(1001.202), new NumberEval(-8808), "-8810018");
            // format contains 0
            AssertText(new NumberEval(43368.0), new NumberEval(909), "9433689");
        }

        [Test]
        public void TestTextErrorAsFormat()
        {
            foreach(ErrorEval errorEval in EXCEL_ERRORS)
            {
                AssertText(new NumberEval(3.14), errorEval, errorEval);
                AssertText(BoolEval.TRUE, errorEval, errorEval);
                AssertText(BoolEval.FALSE, errorEval, errorEval);
            }
        }

        [Test]
        public void TestTextErrorAsValue()
        {
            foreach(ErrorEval errorEval in EXCEL_ERRORS)
            {
                AssertText(errorEval, new StringEval("#0.000"), errorEval);
                AssertText(errorEval, new StringEval("yyyymmmdd"), errorEval);
            }
        }

        // Test cases from the workbook attached to the bug 67475 which were failing and are fixed by the patch

        [Test]
        public void TestTextEmptyStringWithDateFormat()
        {
            AssertText(new StringEval(""), new StringEval("yyyymmmdd"), "");
        }

        [Test]
        public void TestTextAnyTextWithDateFormat()
        {
            AssertText(new StringEval("anyText"), new StringEval("yyyymmmdd"), "anyText");
        }

        [Test]
        public void TestTextBooleanWithDateFormat()
        {
            AssertText(BoolEval.TRUE, new StringEval("yyyymmmdd"), BoolEval.TRUE.StringValue);
            AssertText(BoolEval.FALSE, new StringEval("yyyymmmdd"), BoolEval.FALSE.StringValue);
        }

        [Test]
        public void TestTextNumberWithBooleanFormat()
        {
            AssertText(new NumberEval(43368), BoolEval.TRUE, ErrorEval.VALUE_INVALID);
            AssertText(new NumberEval(43368), BoolEval.FALSE, ErrorEval.VALUE_INVALID);

            AssertText(new NumberEval(3.14), BoolEval.TRUE, ErrorEval.VALUE_INVALID);
            AssertText(new NumberEval(3.14), BoolEval.FALSE, ErrorEval.VALUE_INVALID);
        }

        [Test]
        public void TestTextEmptyStringWithNumberFormat()
        {
            AssertText(new StringEval(""), new StringEval("#0.000"), "");
        }

        [Test]
        public void TestTextAnyTextWithNumberFormat()
        {
            AssertText(new StringEval("anyText"), new StringEval("#0.000"), "anyText");
        }

        [Test]
        public void TestTextBooleanWithNumberFormat()
        {
            AssertText(BoolEval.TRUE, new StringEval("#0.000"), BoolEval.TRUE.StringValue);
            AssertText(BoolEval.FALSE, new StringEval("#0.000"), BoolEval.FALSE.StringValue);
        }

        private void AssertText(ValueEval valueArg, ValueEval formatArg, string expectedResult)
        {
            ValueEval[] args = { valueArg, formatArg };
            ValueEval result = TextFunction.TEXT.Evaluate(args, -1, -1);

            ClassicAssert.IsTrue(result is StringEval, "Expected StringEval got " + result.GetType().Name);
            ClassicAssert.AreEqual(expectedResult, ((StringEval) result).StringValue);
        }

        private void AssertText(ValueEval valueArg, ValueEval formatArg, ErrorEval expectedResult)
        {
            ValueEval[] args = { valueArg, formatArg };
            ValueEval result = TextFunction.TEXT.Evaluate(args, -1, -1);

            ClassicAssert.IsTrue(result is ErrorEval, "Expected ErrorEval got " + result.GetType().Name);
            ClassicAssert.AreEqual(expectedResult, result);
        }

        [Test]
        public void TestTextMMM()
        {
            System.Threading.Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            Text.Formatter = new DataFormatter(CultureInfo.CurrentCulture);

            DateTime dt = new DateTime(2022, 2, 28);
            AssertText(new NumberEval(DateUtil.GetExcelDate(dt)), new StringEval("MMM"), "Feb");
        }

        [Test]
        public void TestTextMMMStringInput()
        {
            System.Threading.Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            Text.Formatter = new DataFormatter(CultureInfo.CurrentCulture);

            // https://apache.org
            string dateInput = "02/28/2022";
            AssertText(new StringEval(dateInput), new StringEval("MMM"), "Feb");
        }
    }
}
/*
 *  ====================================================================
 *    Licensed to the Apache Software Foundation (ASF) under one or more
 *    contributor license agreements.  See the NOTICE file distributed with
 *    this work for Additional information regarding copyright ownership.
 *    The ASF licenses this file to You under the Apache License, Version 2.0
 *    (the "License"); you may not use this file except in compliance with
 *    the License.  You may obtain a copy of the License at
 *
 *        http://www.apache.org/licenses/LICENSE-2.0
 *
 *    Unless required by applicable law or agreed to in writing, software
 *    distributed under the License is distributed on an "AS IS" BASIS,
 *    WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 *    See the License for the specific language governing permissions and
 *    limitations under the License.
 * ====================================================================
 */

namespace TestCases.XSSF.Streaming
{
    using NPOI.OpenXmlFormats.Spreadsheet;
    using NPOI.SS;
    using NPOI.SS.UserModel;
    using NPOI.XSSF;
    using NPOI.XSSF.Streaming;
    using NPOI.XSSF.UserModel;
    using NUnit.Framework;using NUnit.Framework.Legacy;
    using System;
    using System.IO;
    using TestCases.SS.UserModel;

    /**
     * Tests various functionality having to do with {@link SXSSFCell}.  For instance support for
     * particular datatypes, etc.
     */
    //[Ignore("This may cause file access denied")]
    public class TestSXSSFCell : BaseTestXCell
    {

        public TestSXSSFCell()
            : base(SXSSFITestDataProvider.instance)
        {

        }

        [TearDown]
        public static void TearDown() {
            //SXSSFITestDataProvider.instance.Cleanup();
        }

        [Test]
        public void TestPreserveSpaces()
        {
            String[] samplesWithSpaces = {
                " POI",
                "POI ",
                " POI ",
                "\nPOI",
                "\n\nPOI \n",
            };
            foreach (String str in samplesWithSpaces) 
            {
                using(var swb = _testDataProvider.CreateWorkbook())
                {
                    ICell sCell = swb.CreateSheet().CreateRow(0).CreateCell(0);
                    sCell.SetCellValue(str);
                    ClassicAssert.AreEqual(sCell.StringCellValue, str);

                    // read back as XSSF and check that xml:spaces="preserve" is Set
                    using(var xwb = (XSSFWorkbook) _testDataProvider.WriteOutAndReadBack(swb))
                    {
                        XSSFCell xCell = xwb.GetSheetAt(0).GetRow(0).GetCell(0) as XSSFCell;

                        CT_Rst is1 = xCell.GetCTCell().@is;
                        ClassicAssert.IsNotNull(is1);
                        //XmlCursor c = is1.NewCursor();
                        //c.ToNextToken();
                        //String t = c.GetAttributeText(new QName("http://www.w3.org/XML/1998/namespace", "space"));
                        //c.Dispose();

                        ClassicAssert.IsTrue(is1.XmlText.Contains("xml:space=\"preserve\""));
                        //write is1 to xml stream writer ,get the xml text and parse it and get space attr.
                        //ClassicAssert.AreEqual("preserve", t, "expected xml:spaces=\"preserve\" \"" + str + "\"");
                    }
                }
            }
        }

        [Test]
        public void TestSetErrorValeFormula()
        {
            Assume.That(false, "This test is disabled because it fails for SXSSF because " +
                        "handling of errors in formulas is slightly different than in XSSF, " +
                        "but this proved to be non-trivial to solve...");
        }

        [Test]
        public void TestFormulaRichTextMaxLengthAndRemoveFormula()
        {
            using (SXSSFWorkbook wb = new SXSSFWorkbook())
            {
                ICell cell = wb.CreateSheet().CreateRow(0).CreateCell(0);
                cell.SetCellFormula("B2&\"?\"");
                cell.SetCellValue(wb.GetCreationHelper().CreateRichTextString("rich <text> & spaces "));
                ClassicAssert.AreEqual(CellType.Formula, cell.CellType);
                ClassicAssert.AreEqual(CellType.String, cell.CachedFormulaResultType);
                ClassicAssert.AreEqual("rich <text> & spaces ", cell.RichStringCellValue.String);

                string tooLong = new string('x', SpreadsheetVersion.EXCEL2007.MaxTextLength + 1);
                Assert.Throws<ArgumentException>(() => cell.SetCellValue(tooLong));
                Assert.Throws<ArgumentException>(() => cell.SetCellValue(wb.GetCreationHelper().CreateRichTextString(tooLong)));
                ClassicAssert.AreEqual(CellType.Formula, cell.CellType);
                ClassicAssert.AreEqual("rich <text> & spaces ", cell.StringCellValue);

                ((SXSSFCell)cell).RemoveFormula();
                ClassicAssert.AreEqual(CellType.String, cell.CellType);
                ClassicAssert.AreEqual("rich <text> & spaces ", cell.StringCellValue);
            }
        }

        [TestCase(false)]
        [TestCase(true)]
        public void TestSetCellFormulaPreservesValue(bool useProperty)
        {
            using (SXSSFWorkbook wb = new SXSSFWorkbook())
            {
                IRow row = wb.CreateSheet().CreateRow(0);
                void Apply(ICell c, string f) { if (useProperty) c.CellFormula = f; else c.SetCellFormula(f); }

                ICell num = row.CreateCell(0); num.SetCellValue(23.5); Apply(num, "B1");
                ClassicAssert.AreEqual(CellType.Numeric, num.CachedFormulaResultType);
                ClassicAssert.AreEqual(23.5, num.NumericCellValue);

                ICell str = row.CreateCell(1); str.SetCellValue("cached"); Apply(str, "C1");
                ClassicAssert.AreEqual(CellType.String, str.CachedFormulaResultType);
                ClassicAssert.AreEqual("cached", str.StringCellValue);

                ICell b = row.CreateCell(2); b.SetCellValue(true); Apply(b, "D1");
                ClassicAssert.AreEqual(CellType.Boolean, b.CachedFormulaResultType);
                ClassicAssert.IsTrue(b.BooleanCellValue);

                ICell err = row.CreateCell(3); err.SetCellErrorValue(FormulaError.DIV0.Code); Apply(err, "E1");
                ClassicAssert.AreEqual(CellType.Error, err.CachedFormulaResultType);
                ClassicAssert.AreEqual(FormulaError.DIV0.Code, err.ErrorCellValue);
            }
        }

        [Test]
        public void TestStringFormulaToBooleanAndInvalidErrorRecovery()
        {
            byte[] bytes;
            using (SXSSFWorkbook wb = new SXSSFWorkbook(null, 1, false, false))
            {
                ISheet sheet = wb.CreateSheet("S");
                IRow row = sheet.CreateRow(0);

                ICell nonBool = row.CreateCell(0); nonBool.SetCellValue("abc"); nonBool.SetCellFormula("B1");
                nonBool.SetCellType(CellType.Boolean);
                ClassicAssert.IsFalse(nonBool.BooleanCellValue);

                ICell uninit = row.CreateCell(1, CellType.String);
                ClassicAssert.AreEqual("", uninit.StringCellValue);
                uninit.SetCellFormula("B2"); uninit.SetCellType(CellType.Boolean);
                ClassicAssert.IsFalse(uninit.BooleanCellValue);

                ICell err = row.CreateCell(2); err.SetCellFormula("B3");
                Assert.Throws<ArgumentException>(() => err.SetCellErrorValue((byte)123));
                err.SetCellErrorValue(FormulaError.NA.Code);

                sheet.CreateRow(1);
                using (MemoryStream ms = new MemoryStream()) { wb.Write(ms); bytes = ms.ToArray(); }
            }

            using (MemoryStream ms = new MemoryStream(bytes))
            using (XSSFWorkbook xwb = new XSSFWorkbook(ms))
            {
                ICell errBack = xwb.GetSheet("S").GetRow(0).GetCell(2);
                ClassicAssert.AreEqual(CellType.Error, errBack.CachedFormulaResultType);
                ClassicAssert.AreEqual(FormulaError.NA.Code, errBack.ErrorCellValue);
            }
        }
    }

}
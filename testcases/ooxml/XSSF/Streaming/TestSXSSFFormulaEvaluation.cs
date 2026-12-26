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
    using NPOI.SS.UserModel;
    using NPOI.XSSF;
    using NPOI.XSSF.Streaming;
    using NPOI.XSSF.UserModel;
    using NUnit.Framework;using NUnit.Framework.Legacy;
    using System;
    using System.IO;
    using System.IO.Compression;
    using System.Xml.Linq;
    using TestCases.SS.UserModel;

    /**
     * Formula Evaluation with SXSSF.
     * 
     * Note that SXSSF can only Evaluate formulas where the
     *  cell is in the current window, and all references
     *  from the cell are in the current window
     */
    [TestFixture]
    public class TestSXSSFFormulaEvaluation : BaseTestFormulaEvaluator
    {
        public TestSXSSFFormulaEvaluation()
            : base(SXSSFITestDataProvider.instance)
        {
        }
        /**
         * EvaluateAll will normally fail, as any reference or
         *  formula outside of the window will fail, and any
         *  non-active sheets will fail
         */
        [Test]

        public void TestEvaluateAllFails()
        {
            SXSSFWorkbook wb = new SXSSFWorkbook(5);
            SXSSFSheet s = wb.CreateSheet() as SXSSFSheet;

            IFormulaEvaluator eval = wb.GetCreationHelper().CreateFormulaEvaluator();

            s.CreateRow(0).CreateCell(0).CellFormula = (/*setter*/"1+2");
            s.CreateRow(1).CreateCell(0).CellFormula = (/*setter*/"A21");
            for (int i = 2; i < 19; i++) { s.CreateRow(i); }

            // Cells outside window will fail, whether referenced or not
            s.CreateRow(19).CreateCell(0).CellFormula = (/*setter*/"A1+A2");
            s.CreateRow(20).CreateCell(0).CellFormula = (/*setter*/"A1+A11+100");
            try
            {
                eval.EvaluateAll();
                Assert.Fail("Evaluate All shouldn't work, as some cells outside the window");
            }
            catch (RowFlushedException)
            {
                // Expected
            }


            // Inactive sheets will fail
            XSSFWorkbook xwb = new XSSFWorkbook();
            xwb.CreateSheet("Open");
            xwb.CreateSheet("Closed");

            wb.Close();
            wb = new SXSSFWorkbook(xwb, 5);
            s = wb.GetSheet("Closed") as SXSSFSheet;
            s.FlushRows();
            s = wb.GetSheet("Open") as SXSSFSheet;
            s.CreateRow(0).CreateCell(0).CellFormula = (/*setter*/"1+2");

            eval = wb.GetCreationHelper().CreateFormulaEvaluator();
            try
            {
                eval.EvaluateAll();
                Assert.Fail("Evaluate All shouldn't work, as sheets flushed");
            }
            catch (SheetsFlushedException) { }

            wb.Close();
        }

        [Test]
        public void TestEvaluateRefOutsideWindowFails()
        {
            SXSSFWorkbook wb = new SXSSFWorkbook(5);
            SXSSFSheet s = wb.CreateSheet() as SXSSFSheet;

            s.CreateRow(0).CreateCell(0).CellFormula = (/*setter*/"1+2");
            ClassicAssert.AreEqual(false, s.AllRowsFlushed);
            ClassicAssert.AreEqual(-1, s.LastFlushedRowNumber);

            for (int i = 1; i <= 19; i++) { s.CreateRow(i); }
            ICell c = s.CreateRow(20).CreateCell(0);
            c.CellFormula = (/*setter*/"A1+100");

            ClassicAssert.AreEqual(false, s.AllRowsFlushed);
            ClassicAssert.AreEqual(15, s.LastFlushedRowNumber);

            IFormulaEvaluator eval = wb.GetCreationHelper().CreateFormulaEvaluator();
            try
            {
                eval.EvaluateFormulaCell(c);
                Assert.Fail("Evaluate shouldn't work, as reference outside the window");
            }
            catch (RowFlushedException)
            {
                // Expected
            }

            wb.Close();
        }

        /**
         * If all formula cells + their references are inside the window,
         *  then Evaluation works
         */
        [Test]
        public void TestEvaluateAllInWindow()
        {
            SXSSFWorkbook wb = new SXSSFWorkbook(5);
            SXSSFSheet s = wb.CreateSheet() as SXSSFSheet;
            s.CreateRow(0).CreateCell(0).CellFormula = (/*setter*/"1+2");
            s.CreateRow(1).CreateCell(1).CellFormula = (/*setter*/"A1+10");
            s.CreateRow(2).CreateCell(2).CellFormula = (/*setter*/"B2+100");

            IFormulaEvaluator eval = wb.GetCreationHelper().CreateFormulaEvaluator();
            eval.EvaluateAll();

            ClassicAssert.AreEqual(3, (int)s.GetRow(0).GetCell(0).NumericCellValue);
            ClassicAssert.AreEqual(13, (int)s.GetRow(1).GetCell(1).NumericCellValue);
            ClassicAssert.AreEqual(113, (int)s.GetRow(2).GetCell(2).NumericCellValue);

            wb.Close();
        }

        [Test]
        public void TestEvaluateRefInsideWindow()
        {
            SXSSFWorkbook wb = new SXSSFWorkbook(5);
            SXSSFSheet s = wb.CreateSheet() as SXSSFSheet;

            IFormulaEvaluator eval = wb.GetCreationHelper().CreateFormulaEvaluator();

            SXSSFCell c = s.CreateRow(0).CreateCell(0) as SXSSFCell;
            c.SetCellValue(1.5);

            c = s.CreateRow(1).CreateCell(0) as SXSSFCell;
            c.CellFormula = (/*setter*/"A1*2");

            ClassicAssert.AreEqual(0, (int)c.NumericCellValue);
            eval.EvaluateFormulaCell(c);
            ClassicAssert.AreEqual(3, (int)c.NumericCellValue);

            wb.Close();
        }

        [Test]
        public void TestEvaluateSimple()
        {
            SXSSFWorkbook wb = new SXSSFWorkbook(5);
            SXSSFSheet s = wb.CreateSheet() as SXSSFSheet;

            IFormulaEvaluator eval = wb.GetCreationHelper().CreateFormulaEvaluator();

            SXSSFCell c = s.CreateRow(0).CreateCell(0) as SXSSFCell;
            c.CellFormula = (/*setter*/"1+2");
            ClassicAssert.AreEqual(0, (int)c.NumericCellValue);
            eval.EvaluateFormulaCell(c);
            ClassicAssert.AreEqual(3, (int)c.NumericCellValue);

            c = s.CreateRow(1).CreateCell(0) as SXSSFCell;
            c.CellFormula = (/*setter*/"CONCATENATE(\"hello\",\" \",\"world\")");
            eval.EvaluateFormulaCell(c);
            ClassicAssert.AreEqual("hello world", c.StringCellValue);
        }

        [Test]
        public override void TestUpdateCachedFormulaResultFromErrorToNumber_bug46479() 
        {
            Assume.That(false, "This test is disabled because it fails for SXSSF because " +
                        "handling of errors in formulas is slightly different than in XSSF, " +
                        "but this proved to be non-trivial to solve...");
        }

        [TestCase(false, true)]
        [TestCase(true, false)]
        public void TestEvaluateAndReopenAllResultTypes(bool useSharedStringsTable, bool useEvaluateAll)
        {
            string specialText = "  a<b & \"c\" > d  ";
            DateTime expectedDate = new DateTime(2024, 2, 29);

            byte[] bytes;
            using (SXSSFWorkbook wb = new SXSSFWorkbook(null, 100, false, useSharedStringsTable))
            {
                IRow row = wb.CreateSheet("Data").CreateRow(0);
                row.CreateCell(0).SetCellValue(specialText);
                row.CreateCell(1).SetCellValue(70);
                string[] formulas = { "B1*2", "DATE(2024,2,29)", "A1&\"!\"", "IF(B1<0,\"x\",\"\")", "CHAR(10)", "\"   \"", "B1>50", "B1<50", "NA()" };
                for (int i = 0; i < formulas.Length; i++)
                    row.CreateCell(i + 2).SetCellFormula(formulas[i]);

                IFormulaEvaluator eval = wb.GetCreationHelper().CreateFormulaEvaluator();
                if (useEvaluateAll) eval.EvaluateAll();
                else for (int i = 2; i <= 10; i++) eval.EvaluateFormulaCell(row.GetCell(i));

                ClassicAssert.AreEqual(CellType.Formula, row.GetCell(4).CellType);
                ClassicAssert.AreEqual(specialText + "!", row.GetCell(4).StringCellValue);
                ClassicAssert.AreEqual(expectedDate, row.GetCell(3).DateCellValue);

                using (MemoryStream ms = new MemoryStream()) { wb.Write(ms); bytes = ms.ToArray(); }
            }

            using (MemoryStream ms = new MemoryStream(bytes))
            using (ZipArchive zip = new ZipArchive(ms, ZipArchiveMode.Read))
            using (Stream s = zip.GetEntry("xl/worksheets/sheet1.xml").Open())
            {
                XDocument doc = XDocument.Load(s, LoadOptions.PreserveWhitespace);
                XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                XElement CellXml(string r) => System.Linq.Enumerable.First(doc.Descendants(ns + "c"), c => (string)c.Attribute("r") == r);

                ClassicAssert.IsNull(CellXml("C1").Attribute("t"));
                ClassicAssert.AreEqual("140", CellXml("C1").Element(ns + "v")?.Value);
                ClassicAssert.AreEqual("str", (string)CellXml("E1").Attribute("t"));
                ClassicAssert.AreEqual("str", (string)CellXml("F1").Attribute("t"));
                ClassicAssert.IsNull(CellXml("F1").Element(ns + "v"));
                ClassicAssert.AreEqual("preserve", (string)CellXml("G1").Element(ns + "v")?.Attribute(XNamespace.Xml + "space"));
                ClassicAssert.AreEqual("preserve", (string)CellXml("H1").Element(ns + "v")?.Attribute(XNamespace.Xml + "space"));
                ClassicAssert.AreEqual("b", (string)CellXml("I1").Attribute("t"));
                ClassicAssert.AreEqual("1", CellXml("I1").Element(ns + "v")?.Value);
                ClassicAssert.AreEqual("b", (string)CellXml("J1").Attribute("t"));
                ClassicAssert.AreEqual("0", CellXml("J1").Element(ns + "v")?.Value);
                ClassicAssert.AreEqual("e", (string)CellXml("K1").Attribute("t"));
                ClassicAssert.AreEqual("#N/A", CellXml("K1").Element(ns + "v")?.Value);
            }

            using (MemoryStream ms = new MemoryStream(bytes))
            using (XSSFWorkbook xwb = new XSSFWorkbook(ms))
            {
                IRow xr = xwb.GetSheet("Data").GetRow(0);
                ClassicAssert.AreEqual(specialText, xr.GetCell(0).StringCellValue);
                ClassicAssert.AreEqual(70.0, xr.GetCell(1).NumericCellValue);
                CellType[] expectedTypes = { CellType.Numeric, CellType.Numeric, CellType.String, CellType.String, CellType.String, CellType.String, CellType.Boolean, CellType.Boolean, CellType.Error };
                for (int i = 0; i < expectedTypes.Length; i++)
                {
                    ClassicAssert.AreEqual(CellType.Formula, xr.GetCell(i + 2).CellType);
                    ClassicAssert.AreEqual(expectedTypes[i], xr.GetCell(i + 2).CachedFormulaResultType);
                }
                ClassicAssert.AreEqual(140.0, xr.GetCell(2).NumericCellValue);
                ClassicAssert.AreEqual(expectedDate, xr.GetCell(3).DateCellValue);
                ClassicAssert.AreEqual(specialText + "!", xr.GetCell(4).StringCellValue);
                ClassicAssert.AreEqual("", xr.GetCell(5).StringCellValue);
                ClassicAssert.AreEqual("\n", xr.GetCell(6).StringCellValue);
                ClassicAssert.AreEqual("   ", xr.GetCell(7).StringCellValue);
                ClassicAssert.IsTrue(xr.GetCell(8).BooleanCellValue);
                ClassicAssert.IsFalse(xr.GetCell(9).BooleanCellValue);
                ClassicAssert.AreEqual(FormulaError.NA.Code, xr.GetCell(10).ErrorCellValue);
            }
        }

        [Test]
        public void TestFlushedRowsKeepEvaluatedFormulaResults()
        {
            byte[] bytes;
            using (SXSSFWorkbook wb = new SXSSFWorkbook(2))
            {
                ISheet sheet = wb.CreateSheet("Stream");
                IFormulaEvaluator eval = wb.GetCreationHelper().CreateFormulaEvaluator();
                IRow r0 = sheet.CreateRow(0);
                r0.CreateCell(0).SetCellValue(10);
                r0.CreateCell(1).SetCellFormula("\"row0-\"&A1");
                r0.CreateCell(2).SetCellFormula("A1=10");
                r0.CreateCell(3).SetCellFormula("1/0");
                for (int i = 1; i <= 3; i++) eval.EvaluateFormulaCell(r0.GetCell(i));
                sheet.CreateRow(1);
                sheet.CreateRow(2);
                sheet.CreateRow(3);
                Assert.Throws<RowFlushedException>(() => eval.EvaluateAll());
                using (MemoryStream ms = new MemoryStream()) { wb.Write(ms); bytes = ms.ToArray(); }
            }

            using (MemoryStream ms = new MemoryStream(bytes))
            using (XSSFWorkbook xwb = new XSSFWorkbook(ms))
            {
                IRow r0 = xwb.GetSheet("Stream").GetRow(0);
                ClassicAssert.AreEqual("row0-10", r0.GetCell(1).StringCellValue);
                ClassicAssert.IsTrue(r0.GetCell(2).BooleanCellValue);
                ClassicAssert.AreEqual(FormulaError.DIV0.Code, r0.GetCell(3).ErrorCellValue);
            }
        }

        [Test]
        public void TestInternalErrorLabelsDoNotReachSavedXml()
        {
            byte[] bytes;
            using (SXSSFWorkbook wb = new SXSSFWorkbook())
            {
                IRow row = wb.CreateSheet("Err").CreateRow(0);
                row.CreateCell(0).SetCellFormula("A1");
                row.CreateCell(1).SetCellFormula("NA()");
                wb.GetCreationHelper().CreateFormulaEvaluator().EvaluateFormulaCell(row.GetCell(0));
                row.GetCell(1).SetCellErrorValue(FormulaError.FUNCTION_NOT_IMPLEMENTED.Code);
                using (MemoryStream ms = new MemoryStream()) { wb.Write(ms); bytes = ms.ToArray(); }
            }

            using (MemoryStream ms = new MemoryStream(bytes))
            using (ZipArchive zip = new ZipArchive(ms, ZipArchiveMode.Read))
            using (StreamReader sr = new StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml").Open()))
            {
                string xml = sr.ReadToEnd();
                ClassicAssert.IsFalse(xml.Contains("~CIRCULAR~REF~"));
                ClassicAssert.IsFalse(xml.Contains("~FUNCTION~NOT~IMPLEMENTED~"));
                ClassicAssert.IsTrue(xml.Contains("<c r=\"A1\"><f>A1</f></c>"));
                ClassicAssert.IsTrue(xml.Contains("<c r=\"B1\"><f>NA()</f></c>"));
            }
        }
    }

}
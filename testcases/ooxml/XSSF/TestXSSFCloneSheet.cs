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

namespace TestCases.XSSF
{
    using System;
    using System.IO;
    using NPOI.SS.UserModel;
    using NPOI.Util;
    using NPOI.XSSF;
    using NPOI.XSSF.UserModel;
    using NUnit.Framework;using NUnit.Framework.Legacy;
    using TestCases.HSSF;
    using TestCases.SS.UserModel;

    [TestFixture]
    public class TestXSSFCloneSheet : BaseTestCloneSheet
    {
        public TestXSSFCloneSheet()
            : base(HSSFITestDataProvider.Instance)
        {
        }

        private static String OTHER_SHEET_NAME = "Another";
        private static String VALID_SHEET_NAME = "Sheet01";
        private XSSFWorkbook wb;

        [SetUp]
        public void SetUp() {
            wb = new XSSFWorkbook();
            wb.CreateSheet(VALID_SHEET_NAME);
        }

        [Test]
        public void TestCloneSheetIntStringValidName() {
            ISheet cloned = wb.CloneSheet(0, OTHER_SHEET_NAME);
            ClassicAssert.AreEqual(OTHER_SHEET_NAME, cloned.SheetName);
            ClassicAssert.AreEqual(2, wb.NumberOfSheets);
        }

        [Test]
        public void TestCloneSheetIntStringInvalidName() {
            try {
                wb.CloneSheet(0, VALID_SHEET_NAME);
                Assert.Fail("Should fail");
            } catch (ArgumentException) {
                // expected here
            }
            ClassicAssert.AreEqual(1, wb.NumberOfSheets);
        }

        [Test]
        public void TestCloneSheetWithNewHyperlink()
        {
            using (XSSFWorkbook wb = new XSSFWorkbook())
            {
                ICell cell = wb.CreateSheet("Links").CreateRow(0).CreateCell(0);
                IHyperlink link = wb.GetCreationHelper().CreateHyperlink(HyperlinkType.Url);
                link.Address = "https://example.org/";
                cell.Hyperlink = link;

                ISheet cloned = wb.CloneSheet(0);
                ClassicAssert.AreEqual("https://example.org/", cloned.GetRow(0).GetCell(0).Hyperlink.Address);

                using (XSSFWorkbook wbBack = (XSSFWorkbook)XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    for (int i = 0; i < 2; i++)
                    {
                        IHyperlink back = wbBack.GetSheetAt(i).GetRow(0).GetCell(0).Hyperlink;
                        ClassicAssert.AreEqual("https://example.org/", back.Address, "sheet " + i);
                    }
                }
            }
        }

        [Test]
        public void TestCloneSheetWithReadAndNewHyperlinks()
        {
            using (XSSFWorkbook wb = new XSSFWorkbook())
            {
                ISheet sheet = wb.CreateSheet("Links");
                IHyperlink first = wb.GetCreationHelper().CreateHyperlink(HyperlinkType.Url);
                first.Address = "https://example.org/read";
                sheet.CreateRow(0).CreateCell(0).Hyperlink = first;

                using (XSSFWorkbook read = (XSSFWorkbook)XSSFTestDataSamples.WriteOutAndReadBack(wb))
                {
                    IHyperlink added = read.GetCreationHelper().CreateHyperlink(HyperlinkType.Email);
                    added.Address = "mailto:dev@example.org";
                    read.GetSheetAt(0).CreateRow(1).CreateCell(0).Hyperlink = added;

                    read.CloneSheet(0);

                    using (XSSFWorkbook wbBack = (XSSFWorkbook)XSSFTestDataSamples.WriteOutAndReadBack(read))
                    {
                        for (int i = 0; i < 2; i++)
                        {
                            ISheet back = wbBack.GetSheetAt(i);
                            ClassicAssert.AreEqual("https://example.org/read", back.GetRow(0).GetCell(0).Hyperlink.Address, "sheet " + i);
                            ClassicAssert.AreEqual("mailto:dev@example.org", back.GetRow(1).GetCell(0).Hyperlink.Address, "sheet " + i);
                        }
                    }
                }
            }
        }

        [Test]
        public void Test60512()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("60512.xlsm");

            ClassicAssert.AreEqual(1, wb.NumberOfSheets);
            ISheet sheet = wb.CloneSheet(0);
            ClassicAssert.IsNotNull(sheet);
            ClassicAssert.AreEqual(2, wb.NumberOfSheets);


            IWorkbook wbBack = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            ClassicAssert.IsNotNull(wbBack);
            wbBack.Close();

            wb.Close();
        }
    }

}
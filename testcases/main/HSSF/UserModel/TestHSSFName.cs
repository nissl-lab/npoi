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

namespace TestCases.HSSF.UserModel
{
    using System;
    using System.Reflection;
    using NUnit.Framework;using NUnit.Framework.Legacy;
    using NPOI.HSSF.Model;
    using NPOI.HSSF.Record;
    using NPOI.HSSF.UserModel;
    using NPOI.SS.Formula;
    using NPOI.SS.Formula.PTG;
    using NPOI.SS.UserModel;
    using NPOI.SS.Util;
    using TestCases.SS.UserModel;

    /**
     * Tests various functionality having to do with {@link NPOI.SS.usermodel.Name}.
     *
     * @author Andrew C. Oliver (acoliver at apache dot org)
     * @author ROMANL
     * @author Danny Mui (danny at muibros.com)
     * @author Amol S. Deshmukh &lt; amol at ap ache dot org &gt;
     */
    [TestFixture]
    public class TestHSSFName : BaseTestNamedRange
    {
        public TestHSSFName()
            : base(HSSFITestDataProvider.Instance)
        {

        }

        /**
         * For manipulating the internals of {@link HSSFName} during Testing.<br/>
         * Some Tests need a {@link NameRecord} with unusual state, not normally producible by POI.
         * This method achieves the aims at low cost without augmenting the POI usermodel api.
         * @return a reference to the wrapped {@link NameRecord} 
         */
        public static NameRecord GetNameRecord(IName definedName)
        {

            FieldInfo f;
            f = typeof(HSSFName).GetField("_definedNameRec", BindingFlags.Instance | BindingFlags.NonPublic);
            //f.SetAccessible(true);
            return (NameRecord)f.GetValue(definedName);
        }

        [Test]
        public void TestRepeatingRowsAndColumsNames()
        {
            // First Test that Setting RR&C for same sheet more than once only Creates a
            // single  Print_Titles built-in record
            HSSFWorkbook wb = new HSSFWorkbook();
            HSSFSheet sheet = (HSSFSheet)wb.CreateSheet("FirstSheet");

            // set repeating rows and columns twice for the first sheet
            CellRangeAddress cra = CellRangeAddress.ValueOf("A1:A3");
            for (int i = 0; i < 2; i++)
            {
                sheet.RepeatingColumns = (cra);
                sheet.RepeatingRows = (cra);
                sheet.CreateFreezePane(0, 3);
            }
            ClassicAssert.AreEqual(1, wb.NumberOfNames);
            IName nr1 = wb.GetNameAt(0);

            ClassicAssert.AreEqual("Print_Titles", nr1.NameName);
            // TODO - full row references not rendering properly
            // assertEquals("FirstSheet!$A:$A,FirstSheet!$1:$3", nr1.getRefersToFormula());
            ClassicAssert.AreEqual("FirstSheet!$A:$A,FirstSheet!$A$1:$IV$3", nr1.RefersToFormula);

            // Save and re-open
            HSSFWorkbook nwb = HSSFTestDataSamples.WriteOutAndReadBack(wb);

            ClassicAssert.AreEqual(1, nwb.NumberOfNames);
            nr1 = nwb.GetNameAt(0);

            ClassicAssert.AreEqual("Print_Titles", nr1.NameName);
            ClassicAssert.AreEqual("FirstSheet!$A:$A,FirstSheet!$A$1:$IV$3", nr1.RefersToFormula);

            // check that Setting RR&C on a second sheet causes a new Print_Titles built-in
            // name to be Created
            sheet = (HSSFSheet)nwb.CreateSheet("SecondSheet");
            cra = CellRangeAddress.ValueOf("B1:C1");
            sheet.RepeatingColumns = (cra);
            sheet.RepeatingRows = (cra);

            ClassicAssert.AreEqual(2, nwb.NumberOfNames);
            IName nr2 = nwb.GetNameAt(1);

            ClassicAssert.AreEqual("Print_Titles", nr2.NameName);
            ClassicAssert.AreEqual("SecondSheet!$B:$C,SecondSheet!$A$1:$IV$1", nr2.RefersToFormula);
        }
        [TestCase(-1, "SecondName")]
        [TestCase(-1, "sEcOnDnAmE")]
        [TestCase(0, "SecondName")]
        [TestCase(1, "sEcOnDnAmE")]
        public void TestRejectedNameRenamePreservesNames(int sheetIndex, string collisionName)
        {
            using HSSFWorkbook workbook = new HSSFWorkbook();
            workbook.CreateSheet("FirstSheet");
            workbook.CreateSheet("SecondSheet");
            ISheet sheet = workbook.GetSheetAt(sheetIndex == 1 ? 1 : 0);
            IName first = workbook.CreateName();
            first.SheetIndex = sheetIndex;
            first.NameName = "FirstName";
            first.RefersToFormula = sheet.SheetName + "!$A$1";
            IName second = workbook.CreateName();
            second.SheetIndex = sheetIndex;
            second.NameName = "SecondName";
            second.RefersToFormula = sheet.SheetName + "!$B$1";

            IRow row = sheet.CreateRow(0);
            row.CreateCell(0).SetCellValue(3);
            row.CreateCell(1).SetCellValue(5);
            ICell formula = row.CreateCell(2);
            formula.SetCellFormula("FirstName+SecondName");

            ArgumentException error = Assert.Throws<ArgumentException>(() => first.NameName = collisionName);
            string scope = sheetIndex == -1 ? "workbook" : "sheet";
            ClassicAssert.AreEqual("The " + scope + " already contains this name: " + collisionName, error.Message);
            ClassicAssert.AreEqual("FirstName", first.NameName);
            ClassicAssert.AreEqual("SecondName", second.NameName);
            ClassicAssert.AreSame(first, workbook.GetName("FirstName"));
            ClassicAssert.AreSame(second, workbook.GetName("SecondName"));
            ClassicAssert.AreEqual(2, workbook.NumberOfNames);
            ClassicAssert.AreEqual(sheet.SheetName + "!$A$1", first.RefersToFormula);
            ClassicAssert.AreEqual(sheet.SheetName + "!$B$1", second.RefersToFormula);
            ClassicAssert.AreEqual("FirstName+SecondName", formula.CellFormula);

            using HSSFWorkbook reopened = HSSFTestDataSamples.WriteOutAndReadBack(workbook);
            ClassicAssert.AreEqual(2, reopened.NumberOfNames);
            ClassicAssert.AreEqual(sheetIndex, reopened.GetName("FirstName").SheetIndex);
            ClassicAssert.AreEqual(first.RefersToFormula, reopened.GetName("FirstName").RefersToFormula);
            ClassicAssert.AreEqual(sheetIndex, reopened.GetName("SecondName").SheetIndex);
            ClassicAssert.AreEqual(second.RefersToFormula, reopened.GetName("SecondName").RefersToFormula);
            ICell reopenedFormula = reopened.GetSheetAt(sheetIndex == 1 ? 1 : 0).GetRow(0).GetCell(2);
            ClassicAssert.AreEqual("FirstName+SecondName", reopenedFormula.CellFormula);
            ClassicAssert.AreEqual(8.0, reopened.GetCreationHelper().CreateFormulaEvaluator().Evaluate(reopenedFormula).NumberValue);
        }

        [Test]
        public void TestRejectedInitialNamePreservesEmptyName()
        {
            using HSSFWorkbook workbook = new HSSFWorkbook();
            workbook.CreateSheet();
            IName first = workbook.CreateName();
            first.NameName = "ExistingName";
            IName second = workbook.CreateName();
            Assert.Throws<ArgumentException>(() => second.NameName = "ExistingName");
            ClassicAssert.AreEqual("", second.NameName);
            second.NameName = "NewName";
            ClassicAssert.AreEqual("NewName", second.NameName);
        }

        [Test]
        public void TestRenamePreservesScopeAndBuiltInName()
        {
            using HSSFWorkbook workbook = new HSSFWorkbook();
            ISheet sheet = workbook.CreateSheet("FirstSheet");
            sheet.RepeatingColumns = CellRangeAddress.ValueOf("A:A");
            IName builtIn = workbook.GetNameAt(0);
            ClassicAssert.AreEqual("Print_Titles", builtIn.NameName);

            IName global = workbook.CreateName();
            global.NameName = "GlobalName";
            IName local = workbook.CreateName();
            local.SheetIndex = 0;
            local.NameName = "LocalName";
            local.NameName = "LOCALNAME";
            ClassicAssert.AreEqual("LOCALNAME", local.NameName);
            local.NameName = "GlobalName";
            ClassicAssert.AreEqual("GlobalName", local.NameName);

            // A built-in record's effective name comes from its built-in code.
            builtIn.NameName = "GlobalName";
            ClassicAssert.AreEqual("Print_Titles", builtIn.NameName);
            Assert.Throws<ArgumentException>(() => local.NameName = "Print_Titles");
            ClassicAssert.AreEqual("GlobalName", local.NameName);
            ClassicAssert.AreEqual("Print_Titles", builtIn.NameName);
        }

        [Test]
        public void TestRejectedRenamePreservesNameComment()
        {
            using HSSFWorkbook workbook = HSSFTestDataSamples.OpenSampleWorkbook("49185.xls");
            IName first = workbook.GetName("foobarName");
            ClassicAssert.AreEqual("This is a comment", first.Comment);
            IName second = workbook.CreateName();
            second.SheetIndex = first.SheetIndex;
            second.NameName = "SecondName";
            second.RefersToFormula = "20";
            Assert.Throws<ArgumentException>(() => first.NameName = "SecondName");
            ClassicAssert.AreEqual("foobarName", first.NameName);
            ClassicAssert.AreEqual("This is a comment", first.Comment);

            using HSSFWorkbook reopened = HSSFTestDataSamples.WriteOutAndReadBack(workbook);
            IName reopenedName = reopened.GetName("foobarName");
            ClassicAssert.AreEqual("This is a comment", reopenedName.Comment);
            reopenedName.NameName = "ChangedName";
            using HSSFWorkbook renamed = HSSFTestDataSamples.WriteOutAndReadBack(reopened);
            ClassicAssert.AreEqual("This is a comment", renamed.GetName("ChangedName").Comment);
        }

        [Test]
        public void TestNamedRange()
        {
            HSSFWorkbook wb = HSSFTestDataSamples.OpenSampleWorkbook("Simple.xls");

            //Creating new Named Range
            IName newNamedRange = wb.CreateName();

            //Getting Sheet Name for the reference
            String sheetName = wb.GetSheetName(0);

            //Setting its name
            newNamedRange.NameName = "RangeTest";
            //Setting its reference
            newNamedRange.RefersToFormula = sheetName + "!$D$4:$E$8";

            //Getting NAmed Range
            IName namedRange1 = wb.GetNameAt(0);
            //Getting it sheet name
            sheetName = namedRange1.SheetName;
            ClassicAssert.IsNotNull(sheetName);

            // sanity check
            SanityChecker c = new SanityChecker();
            c.CheckHSSFWorkbook(wb);

            wb = HSSFTestDataSamples.WriteOutAndReadBack(wb);
            IName nm = wb.GetNameAt(wb.GetNameIndex("RangeTest"));
            ClassicAssert.IsTrue("RangeTest".Equals(nm.NameName), "Name is " + nm.NameName);
            ClassicAssert.AreEqual(wb.GetSheetName(0) + "!$D$4:$E$8", nm.RefersToFormula);
        }

        /**
         * Reads an excel file already Containing a named range.
         * <p>
         * Addresses Bug <a href="http://issues.apache.org/bugzilla/Show_bug.cgi?id=9632" tarGet="_bug">#9632</a>
         */
        [Test]
        public void TestNamedRead()
        {
            HSSFWorkbook wb = HSSFTestDataSamples.OpenSampleWorkbook("namedinput.xls");

            //Get index of the named range with the name = "NamedRangeName" , which was defined in input.xls as A1:D10
            int NamedRangeIndex = wb.GetNameIndex("NamedRangeName");

            //Getting NAmed Range
            IName namedRange1 = wb.GetNameAt(NamedRangeIndex);
            String sheetName = wb.GetSheetName(0);

            //Getting its reference
            String reference = namedRange1.RefersToFormula;

            ClassicAssert.AreEqual(sheetName + "!$A$1:$D$10", reference);

            IName namedRange2 = wb.GetNameAt(1);

            ClassicAssert.AreEqual(sheetName + "!$D$17:$G$27", namedRange2.RefersToFormula);
            ClassicAssert.AreEqual("SecondNamedRange", namedRange2.NameName);
        }

        /**
         * Reads an excel file already Containing a named range and updates it
         * <p>
         * Addresses Bug <a href="http://issues.apache.org/bugzilla/Show_bug.cgi?id=16411" tarGet="_bug">#16411</a>
         */
        [Test]
        public void TestNamedReadModify()
        {
            HSSFWorkbook wb = HSSFTestDataSamples.OpenSampleWorkbook("namedinput.xls");

            IName name = wb.GetNameAt(0);
            String sheetName = wb.GetSheetName(0);

            ClassicAssert.AreEqual(sheetName + "!$A$1:$D$10", name.RefersToFormula);

            name = wb.GetNameAt(1);
            String newReference = sheetName + "!$A$1:$C$36";

            name.RefersToFormula = newReference;
            ClassicAssert.AreEqual(newReference, name.RefersToFormula);
        }

        /**
         * Test to see if the print area can be retrieved from an excel Created file
         */
        [Test]
        public void TestPrintAreaFileRead()
        {
            HSSFWorkbook workbook = HSSFTestDataSamples.OpenSampleWorkbook("SimpleWithPrintArea.xls");

            String sheetName = workbook.GetSheetName(0);
            String reference = sheetName + "!$A$1:$C$5";

            ClassicAssert.AreEqual(reference, workbook.GetPrintArea(0));
        }

        [Test]
        [Obsolete]
        public void TestDeletedReference()
        {
            HSSFWorkbook wb = HSSFTestDataSamples.OpenSampleWorkbook("24207.xls");
            ClassicAssert.AreEqual(2, wb.NumberOfNames);

            IName name1 = wb.GetNameAt(0);
            ClassicAssert.AreEqual("a", name1.NameName);
            ClassicAssert.AreEqual("Sheet1!$A$1", name1.RefersToFormula);
            wb.GetCreationHelper().CreateAreaReference(name1.RefersToFormula);
            ClassicAssert.IsTrue(true, "Successfully constructed first reference");

            IName name2 = wb.GetNameAt(1);
            ClassicAssert.AreEqual("b", name2.NameName);
            ClassicAssert.AreEqual("Sheet1!#REF!", name2.RefersToFormula);
            ClassicAssert.IsTrue(name2.IsDeleted);
            try
            {
                wb.GetCreationHelper().CreateAreaReference(name2.RefersToFormula);
                Assert.Fail("attempt to supply an invalid reference to AreaReference constructor results in exception");
            }
            catch (ArgumentException)
            { // TODO - use a different exception for this condition
                // expected during successful Test
            }
        }

        /**
         * When Setting A1 type of references with HSSFName.SetRefersToFormula
         * must set the type of operands to Ptg.CLASS_REF,
         * otherwise Created named don't appear in the drop-down to the left of formula bar in Excel
         */
        [Test]
        public void TestTypeOfRootPtg()
        {
            HSSFWorkbook wb = new HSSFWorkbook();
            wb.CreateSheet("CSCO");

            Ptg[] ptgs = HSSFFormulaParser.Parse("CSCO!$E$71", wb, FormulaType.NamedRange, 0);
            foreach (Ptg ptg in ptgs)
            {
                ClassicAssert.AreEqual('R', ptg.RVAType);
            }
        }
    }
}

using NPOI.OpenXmlFormats.Wordprocessing;
using NPOI.XWPF.Model;
using NPOI.XWPF.UserModel;
using NUnit.Framework;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace TestCases.XWPF.UserModel
{
    [TestFixture]
    public class TestXWPFDropDown
    {
        [Test]
        public void TestGetDropDowns()
        {
            using XWPFDocument doc = XWPFTestDataSamples.OpenSampleDocument("DropDowns.docx");
            XWPFTable table = doc.Tables[0];
            // 1. Row 1, Cell 1: Cell-wrapping comboBox (<w:tr><w:sdt><w:sdtContent><w:tc>)
            IList<XWPFDropDownInfo> row1Cell1 = table.GetRow(1).GetDropDowns(1);

            Assert.AreEqual(1, row1Cell1.Count);
            Assert.AreEqual("single drop-down", row1Cell1[0].Title);
            Assert.AreEqual("whole cell", row1Cell1[0].Tag);
            Assert.IsTrue(row1Cell1[0].IsSelected);
            Assert.AreEqual("entire cell drop-down", row1Cell1[0].SelectedValue);
            CollectionAssert.AreEqual(
                new[] { "Choose an item.", "one", "entire cell drop-down" },
                row1Cell1[0].Options.ToArray());

            // 2. Row 1, Cell 2: Two inline dropDownLists (1st selected with Title/Tag, 2nd has <w:temporary/> + <w:showingPlcHdr/>)
            IList<XWPFDropDownInfo> row1Cell2 = table.GetRow(1).GetDropDowns(2);

            Assert.AreEqual(2, row1Cell2.Count);
            Assert.AreEqual("Cell 1, 2", row1Cell2[0].Title);
            Assert.AreEqual("first", row1Cell2[0].Tag);
            Assert.IsTrue(row1Cell2[0].IsSelected);
            Assert.AreEqual("2 drop-downs in one cell", row1Cell2[0].SelectedValue);
            Assert.IsNull(row1Cell2[1].Title);
            Assert.IsNull(row1Cell2[1].Tag);
            Assert.IsFalse(row1Cell2[1].IsSelected);
            Assert.IsNull(row1Cell2[1].SelectedValue);
            CollectionAssert.AreEqual(
                new[] { "Choose an item.", "remove1", "remove2" },
                row1Cell2[1].Options.ToArray());

            // 3. Row 2, Cell 2: Selected w:dropDownList + selected w:comboBox 
            IList<XWPFDropDownInfo> row2Cell2 = table.GetRow(2).GetDropDowns(2);

            Assert.AreEqual(2, row2Cell2.Count);
            Assert.IsTrue(row2Cell2[0].IsSelected);
            Assert.AreEqual("Drop-down after text", row2Cell2[0].SelectedValue);
            CollectionAssert.AreEqual(
                new[] { "Choose an item.", "Drop-down after text" },
                row2Cell2[0].Options.ToArray());
            Assert.IsTrue(row2Cell2[1].IsSelected);
            Assert.AreEqual("second drop-down", row2Cell2[1].SelectedValue);
            CollectionAssert.AreEqual(
                new[] { "Choose an item.", "second drop-down" },
                row2Cell2[1].Options.ToArray());

            // 4. Body Paragraph 3: Selected w:dropDownList + unselected placeholder w:dropDownList
            IList<XWPFDropDownInfo> bodyPara3 = doc.Paragraphs[3].GetDropDowns();

            Assert.AreEqual(2, bodyPara3.Count);
            Assert.IsTrue(bodyPara3[0].IsSelected);
            Assert.AreEqual("Drop-down in paragraph", bodyPara3[0].SelectedValue);
            Assert.IsFalse(bodyPara3[1].IsSelected);
            Assert.IsNull(bodyPara3[1].SelectedValue);
            CollectionAssert.AreEqual(
                new[] { "Choose an item.", "one more drop-down" },
                bodyPara3[1].Options.ToArray());

            // 5. Body Paragraph 5: Legacy Form Field w:ddList ("Dropdown1") with <w:result w:val="1"/> ("second")
            IList<XWPFDropDownInfo> legacyPara5 = doc.Paragraphs[5].GetDropDowns();

            Assert.AreEqual(1, legacyPara5.Count);
            Assert.AreEqual("Dropdown1", legacyPara5[0].Tag);
            Assert.AreEqual("Dropdown1", legacyPara5[0].Title);
            Assert.IsTrue(legacyPara5[0].IsSelected);
            Assert.AreEqual("second", legacyPara5[0].SelectedValue);
            CollectionAssert.AreEqual(
                new[] { "first", "second" },
                legacyPara5[0].Options.ToArray());

            // 6. Empty cell and empty paragraph return empty lists
            Assert.AreEqual(0, table.GetRow(0).GetDropDowns(0).Count);
            Assert.AreEqual(0, doc.Paragraphs[0].GetDropDowns().Count);

            // 7. Row-level GetDropDowns(): returns all 3 dropdowns across Row 1 in column order
            IList<XWPFDropDownInfo> row1All = table.GetRow(1).GetDropDowns();
            Assert.AreEqual(3, row1All.Count);
            Assert.AreEqual("entire cell drop-down", row1All[0].SelectedValue);
            Assert.AreEqual("2 drop-downs in one cell", row1All[1].SelectedValue);
            Assert.IsFalse(row1All[2].IsSelected);

            // 8. Multiple nested tables in one cell
            XWPFTableCell outerCell = table.GetRow(2).GetCell(3);
            // Direct dropdown in outerCell -> "n1"
            IList<XWPFDropDownInfo> n1DropDowns = outerCell.GetDropDowns();
            Assert.AreEqual("n1", n1DropDowns[0].SelectedValue);
            // 1st-level nested table -> "n2"
            XWPFTable nestedTable1 = outerCell.Tables[0];
            IList<XWPFDropDownInfo> n2DropDowns = nestedTable1.GetRow(0).GetDropDowns(1);
            Assert.AreEqual("n2", n2DropDowns[0].SelectedValue);
            // 2nd-level nested table inside nestedTable1(0, 0) -> "n3"
            XWPFTable nestedTable2 = nestedTable1.GetRow(0).GetCell(0).Tables[0];
            IList<XWPFDropDownInfo> n3DropDowns = nestedTable2.GetRow(0).GetDropDowns(0);
            Assert.AreEqual("n3", n3DropDowns[0].SelectedValue);
        }

        [Test]
        public void TestBlockLevelSdtDropDownInTableCell()
        {
            using XWPFDocument doc = new();
            XWPFTable table = doc.CreateTable(1, 1);
            XWPFTableCell cell = table.GetRow(0).GetCell(0);
            // Add <w:sdt> directly to <w:tc> via Items + ItemsElementName
            CT_SdtBlock sdtBlock = new();
            CT_SdtPr sdtPr = sdtBlock.AddNewSdtPr();
            sdtPr.Items.Add(new CT_String { val = "Block Title" });
            sdtPr.ItemsElementName.Add(SdtPrElementType.alias);
            sdtPr.Items.Add(new CT_String { val = "block-tag" });
            sdtPr.ItemsElementName.Add(SdtPrElementType.tag);
            CT_SdtDropDownList ddList = new() {
                listItem = [
                    new CT_SdtListItem { value = "Choose an item." },
                    new CT_SdtListItem { displayText = "Block Option 1", value = "Block Option 1" }
                ]
            };
            sdtPr.Items.Add(ddList);
            sdtPr.ItemsElementName.Add(SdtPrElementType.dropDownList);
            CT_SdtContentBlock contentBlock = sdtBlock.AddNewSdtContent();
            contentBlock.AddNewP().AddNewR().AddNewT().Value = "Block Option 1";
            CT_Tc ctTc = cell.GetCTTc();
            ctTc.Items.Add(sdtBlock);
            ctTc.ItemsElementName.Add(ItemsChoiceTableCellType.sdt);

            // 2. Round-trip through MemoryStream using ToArray()
            byte[] bytes;
            using(MemoryStream ms = new())
            {
                doc.Write(ms);
                bytes = ms.ToArray();
            }

            using MemoryStream readMs = new(bytes);
            using XWPFDocument reloadedDoc = new(readMs);
            IList<XWPFDropDownInfo> dropDowns = reloadedDoc.Tables[0].GetRow(0).GetCell(0).GetDropDowns();

            Assert.AreEqual(1, dropDowns.Count);
            Assert.AreEqual("Block Title", dropDowns[0].Title);
            Assert.AreEqual("block-tag", dropDowns[0].Tag);
            Assert.IsTrue(dropDowns[0].IsSelected);
            Assert.AreEqual("Block Option 1", dropDowns[0].SelectedValue);
            CollectionAssert.AreEqual(
                new[] { "Choose an item.", "Block Option 1" },
                dropDowns[0].Options.ToArray());
        }

        [Test]
        public void TestNestedTableAndNullSafety()
        {
            using XWPFDocument doc = new();
            XWPFTable outerTable = doc.CreateTable(1, 1);
            XWPFTableCell outerCell = outerTable.GetRow(0).GetCell(0);

            // 1. Add a nested table inside outerCell with a dropdown
            CT_Tbl nestedCtTbl = outerCell.GetCTTc().AddNewTbl();
            XWPFTable nestedTable = new(nestedCtTbl, outerCell);
            XWPFTableCell nestedCell = nestedTable.GetRow(0).GetCell(0);

            CT_SdtRun sdtRun = nestedCell.Paragraphs[0].GetCTP().AddNewSdt();
            sdtRun.sdtPr = new CT_SdtPr();

            CT_SdtDropDownList ddList = new() {
                listItem = [
                    new CT_SdtListItem { value = "Choose an item." },
                    new CT_SdtListItem { displayText = "Nested Value", value = "Nested Value" }
                ]
            };
            sdtRun.sdtPr.Items.Add(ddList);
            sdtRun.sdtPr.ItemsElementName.Add(SdtPrElementType.dropDownList);

            sdtRun.sdtContent = new CT_SdtContentRun();
            CT_R run = new();
            run.AddNewT().Value = "Nested Value";
            sdtRun.sdtContent.Items.Add(run);

            // Nested cell finds its dropdown; outer cell stays scoped to its own direct paragraphs
            IList<XWPFDropDownInfo> nestedDropDowns = nestedCell.GetDropDowns();
            Assert.AreEqual(1, nestedDropDowns.Count);
            Assert.AreEqual("Nested Value", nestedDropDowns[0].SelectedValue);
            Assert.AreEqual(0, outerCell.GetDropDowns().Count);

            // 2. Malformed/empty SDT does not throw
            CT_SdtRun emptySdt = outerCell.Paragraphs[0].GetCTP().AddNewSdt();
            emptySdt.sdtContent = new CT_SdtContentRun();
            Assert.AreEqual(0, outerCell.GetDropDowns().Count);

            // 3. Out-of-bounds cell index safely returns empty list
            Assert.AreEqual(0, outerTable.GetRow(0).GetDropDowns(-1).Count);
            Assert.AreEqual(0, outerTable.GetRow(0).GetDropDowns(99).Count);
        }
    }
}
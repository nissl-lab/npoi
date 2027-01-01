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
namespace TestCases.XWPF.UserModel
{
    using NPOI.OpenXmlFormats.Wordprocessing;
    using NPOI.XWPF.UserModel;
    using NUnit.Framework;
    using NUnit.Framework.Legacy;
    using System;
    using System.Collections.Generic;
    using System.IO;
    using System.Xml;


    /**
     * Tests for XWPF Tables
     */
    [TestFixture]
    public class TestXWPFTable
    {
        [TestCase(false)]
        [TestCase(true)]
        public void TestTableMarkupPreservesElementNamesAndAttributes(bool rowContent)
        {
            const string wordprocessingNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            var source = new XmlDocument();
            source.LoadXml($"""
                <w:tbl xmlns:w="{wordprocessingNamespace}">
                  {(rowContent ? "<w:tblPr/><w:tblGrid/>" : "")}
                  <w:bookmarkStart w:id="1" w:name="marker"/>
                  <w:bookmarkEnd w:id="1"/>
                  <w:commentRangeStart w:id="2"/>
                  <w:commentRangeEnd w:id="2"/>
                  <w:customXmlDelRangeStart w:id="3" w:author="editor"/>
                  <w:customXmlDelRangeEnd w:id="3"/>
                  <w:customXmlInsRangeStart w:id="4" w:author="editor"/>
                  <w:customXmlInsRangeEnd w:id="4"/>
                  <w:customXmlMoveFromRangeStart w:id="5" w:author="editor"/>
                  <w:customXmlMoveFromRangeEnd w:id="5"/>
                  <w:customXmlMoveToRangeStart w:id="6" w:author="editor"/>
                  <w:customXmlMoveToRangeEnd w:id="6"/>
                  <w:moveFromRangeStart w:id="7" w:name="movedFrom" w:author="editor"/>
                  <w:moveFromRangeEnd w:id="7"/>
                  <w:moveToRangeStart w:id="8" w:name="movedTo" w:author="editor"/>
                  <w:moveToRangeEnd w:id="8"/>
                </w:tbl>
                """);
            var namespaceManager = new XmlNamespaceManager(source.NameTable);
            namespaceManager.AddNamespace("w", wordprocessingNamespace);
            var table = CT_Tbl.Parse(source.DocumentElement, namespaceManager);

            var saved = SerializeTable(table);
            var actual = saved.GetElementsByTagName("tbl", wordprocessingNamespace)[0].ChildNodes;
            AssertMarkup(source.DocumentElement.ChildNodes, actual);
        }

        [TestCase("<w:tblPr/><w:tblGrid><w:gridCol w:w='1200'/></w:tblGrid><w:bookmarkStart w:id='1' w:name='marker'/>")]
        [TestCase("<w:bookmarkStart w:id='1' w:name='marker'/><w:tblPr/><w:tblGrid><w:gridCol w:w='1200'/></w:tblGrid>")]
        [TestCase("<w:bookmarkStart w:id='1' w:name='marker'/>")]
        public void TestBookmarkAroundTableRowRoundTrip(string beforeRow)
        {
            const string ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            var source = new XmlDocument();
            source.LoadXml($"""
                <w:tbl xmlns:w="{ns}">
                  {beforeRow}
                  <w:tr><w:tc><w:p/></w:tc></w:tr>
                  <w:bookmarkEnd w:id="1"/>
                </w:tbl>
                """);
            var namespaces = new XmlNamespaceManager(source.NameTable);
            namespaces.AddNamespace("w", ns);
            var table = CT_Tbl.Parse(source.DocumentElement, namespaces);

            ClassicAssert.AreEqual(1, table.SizeOfTrArray());
            AssertMarkup(source.DocumentElement.ChildNodes, SerializeTable(table).GetElementsByTagName("tbl", ns)[0].ChildNodes);
        }

        [TestCase("tr")]
        [TestCase("tc")]
        public void TestNestedTableMarkupRoundTrip(string container)
        {
            const string ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            const string markup = """
                <w:bookmarkStart w:id="1" w:name="marker"/><w:bookmarkEnd w:id="1"/>
                <w:commentRangeStart w:id="2"/><w:commentRangeEnd w:id="2"/>
                <w:customXmlInsRangeStart w:id="3" w:author="editor"/><w:customXmlInsRangeEnd w:id="3"/>
                <w:ins w:id="4" w:author="editor" w:date="2026-01-01T00:00:00Z"/>
                """;
            var row = container == "tr" ? $"{markup}<w:tc><w:p/></w:tc>" : $"<w:tc>{markup}<w:p/></w:tc>";
            var source = new XmlDocument();
            source.LoadXml($"<w:tbl xmlns:w='{ns}'><w:tr>{row}</w:tr></w:tbl>");
            var namespaces = new XmlNamespaceManager(source.NameTable);
            namespaces.AddNamespace("w", ns);
            var saved = SerializeTable(CT_Tbl.Parse(source.DocumentElement, namespaces));
            AssertMarkup(source.GetElementsByTagName(container, ns)[0].ChildNodes,
                saved.GetElementsByTagName(container, ns)[0].ChildNodes);
        }

        private static void AssertMarkup(XmlNodeList expected, XmlNodeList actual)
        {
            ClassicAssert.AreEqual(expected.Count, actual.Count);
            for (var i = 0; i < expected.Count; i++)
            {
                ClassicAssert.AreEqual(expected[i].LocalName, actual[i].LocalName);
                for (var j = 0; j < expected[i].Attributes.Count; j++)
                {
                    var attribute = expected[i].Attributes[j];
                    ClassicAssert.AreEqual(attribute.Value, actual[i].Attributes[attribute.LocalName, attribute.NamespaceURI]?.Value);
                }
            }
        }

        [Test]
        public void TestTableRunTrackChangePreservesElementName(
            [Values("del", "ins", "moveFrom", "moveTo")] string elementName, [Values("w", "x")] string prefix)
        {
            const string wordprocessingNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            var source = new XmlDocument();
            source.LoadXml($"""
                <{prefix}:tbl xmlns:{prefix}="{wordprocessingNamespace}">
                  <{prefix}:{elementName} {prefix}:id="42" {prefix}:author="editor" {prefix}:date="2026-01-01T00:00:00Z"/>
                </{prefix}:tbl>
                """);
            var namespaces = new XmlNamespaceManager(source.NameTable);
            namespaces.AddNamespace("w", wordprocessingNamespace);
            var table = CT_Tbl.Parse(source.DocumentElement, namespaces);

            var saved = SerializeTable(table);
            var actual = saved.GetElementsByTagName("tbl", wordprocessingNamespace)[0].FirstChild;
            ClassicAssert.AreEqual(elementName, actual.LocalName);
            ClassicAssert.AreEqual("42", actual.Attributes["id", wordprocessingNamespace].Value);
            ClassicAssert.AreEqual("editor", actual.Attributes["author", wordprocessingNamespace].Value);
            ClassicAssert.AreEqual("2026-01-01T00:00:00Z", actual.Attributes["date", wordprocessingNamespace].Value);
        }

        [Test]
        public void TestRevisionContentRoundTrip([Values("del", "ins", "moveFrom", "moveTo")] string nested)
        {
            const string ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            var source = new XmlDocument();
            source.LoadXml($"""
                <w:tbl xmlns:w="{ns}">
                  <w:ins w:id="1" w:author="editor">
                    <w:bookmarkStart w:id="2" w:name="marker"/><w:bookmarkEnd w:id="2"/>
                    <w:commentRangeStart w:id="3"/><w:commentRangeEnd w:id="3"/>
                    <w:customXmlDelRangeStart w:id="4" w:author="editor"/><w:customXmlDelRangeEnd w:id="4"/>
                    <w:customXmlInsRangeStart w:id="5" w:author="editor"/><w:customXmlInsRangeEnd w:id="5"/>
                    <w:customXmlMoveFromRangeStart w:id="6" w:author="editor"/><w:customXmlMoveFromRangeEnd w:id="6"/>
                    <w:customXmlMoveToRangeStart w:id="7" w:author="editor"/><w:customXmlMoveToRangeEnd w:id="7"/>
                    <w:moveFromRangeStart w:id="8" w:name="movedFrom" w:author="editor"/><w:moveFromRangeEnd w:id="8"/>
                    <w:moveToRangeStart w:id="9" w:name="movedTo" w:author="editor"/><w:moveToRangeEnd w:id="9"/>
                    <w:permStart w:id="10"/>
                    <w:{nested} w:id="11" w:author="editor">
                      <w:commentRangeStart w:id="12"/><w:r><w:t>text</w:t></w:r><w:commentRangeEnd w:id="12"/>
                    </w:{nested}>
                  </w:ins>
                </w:tbl>
                """);
            var namespaces = new XmlNamespaceManager(source.NameTable);
            namespaces.AddNamespace("w", ns);
            var saved = SerializeTable(CT_Tbl.Parse(source.DocumentElement, namespaces));

            var expected = source.DocumentElement.FirstChild;
            var actual = saved.GetElementsByTagName("tbl", ns)[0].FirstChild;
            AssertMarkup(expected.ChildNodes, actual.ChildNodes);
            AssertMarkup(expected.LastChild.ChildNodes, actual.LastChild.ChildNodes);
            ClassicAssert.AreEqual("text", actual.InnerText);
        }

        [Test]
        public void TestTableItemsAddedWithoutElementNames()
        {
            const string wordprocessingNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            var source = new XmlDocument();
            source.LoadXml($"""
                <w:tbl xmlns:w="{wordprocessingNamespace}">
                  <w:bookmarkStart w:id="1" w:name="table"/>
                  <w:tr>
                    <w:bookmarkStart w:id="2" w:name="row"/>
                    <w:tc><w:commentRangeEnd w:id="3"/><w:p/></w:tc>
                  </w:tr>
                </w:tbl>
                """);
            var namespaces = new XmlNamespaceManager(source.NameTable);
            namespaces.AddNamespace("w", wordprocessingNamespace);
            var table = CT_Tbl.Parse(source.DocumentElement, namespaces);
            var row = table.GetTrArray(0);
            var cell = row.GetTcArray(0);

            // Appended items have no name; inserted ones also shift the names of the items after them.
            table.Items.Add(new CT_Markup { id = "4" });
            table.Items1.Add(new CT_Row());
            row.Items.Insert(0, new CT_Tc());
            cell.Items.Insert(0, new CT_P());

            var saved = SerializeTable(table);

            AssertChildren(saved.GetElementsByTagName("tbl", wordprocessingNamespace)[0], "bookmarkStart:1", "customXmlMoveToRangeEnd:4", "tr", "tr");
            AssertChildren(saved.GetElementsByTagName("tr", wordprocessingNamespace)[0], "tc", "bookmarkStart:2", "tc");
            AssertChildren(saved.GetElementsByTagName("tc", wordprocessingNamespace)[1], "p", "commentRangeEnd:3", "p");

            void AssertChildren(XmlNode container, params string[] expected)
            {
                var actual = new List<string>();
                foreach (XmlNode child in container.ChildNodes)
                {
                    var id = child.Attributes?["id", wordprocessingNamespace]?.Value;
                    actual.Add(id == null ? child.LocalName : $"{child.LocalName}:{id}");
                }
                CollectionAssert.AreEqual(expected, actual);
            }
        }

        [TestCase(true, "commentRangeEnd")]
        [TestCase(false, "commentRangeStart")]
        public void TestRemoveFirstOfTwoItemsOfOneType(bool removeElementName, string expected)
        {
            var table = new CT_Tbl();
            table.Items.Add(new CT_MarkupRange { id = "1" });
            table.ItemsElementName.Add(ItemsChoiceType30.commentRangeStart);
            table.Items.Add(new CT_MarkupRange { id = "1" });
            table.ItemsElementName.Add(ItemsChoiceType30.commentRangeEnd);

            table.Items.RemoveAt(0);
            if (removeElementName)
            {
                table.ItemsElementName.RemoveAt(0);
            }

            // The start name fits the end marker's type, so a name left behind is used as it stands.
            var saved = SerializeTable(table).GetElementsByTagName("tbl", "http://schemas.openxmlformats.org/wordprocessingml/2006/main")[0];
            ClassicAssert.AreEqual(1, saved.ChildNodes.Count);
            ClassicAssert.AreEqual(expected, saved.FirstChild.LocalName);
        }

        private static XmlDocument SerializeTable(CT_Tbl table)
        {
            var document = new CT_Document();
            document.AddNewBody();
            document.body.Items.Add(table);
            document.body.ItemsElementName.Add(DocumentBodyItemChoiceType.tbl);
            using var stream = new MemoryStream();
            new DocumentDocument(document).Save(stream);
            var result = new XmlDocument();
            using var saved = new MemoryStream(stream.ToArray());
            result.Load(saved);
            return result;
        }

        [Test]
        public void TestConstructor()
        {
            XWPFDocument doc = new XWPFDocument();
            CT_Tbl ctTable = new CT_Tbl();
            XWPFTable xtab = new XWPFTable(ctTable, doc);
            ClassicAssert.IsNotNull(xtab);
            ClassicAssert.AreEqual(1, ctTable.SizeOfTrArray());
            ClassicAssert.AreEqual(1, ctTable.GetTrArray(0).SizeOfTcArray());
            ClassicAssert.IsNotNull(ctTable.GetTrArray(0).GetTcArray(0).GetPArray(0));

            ctTable = new CT_Tbl();
            xtab = new XWPFTable(ctTable, doc, 3, 2);
            ClassicAssert.IsNotNull(xtab);
            ClassicAssert.AreEqual(3, ctTable.SizeOfTrArray());
            ClassicAssert.AreEqual(2, ctTable.GetTrArray(0).SizeOfTcArray());
            ClassicAssert.IsNotNull(ctTable.GetTrArray(0).GetTcArray(0).GetPArray(0));
        }

        [Test]
        public void TestTblGrid()
        {
            XWPFDocument doc = new XWPFDocument();
            CT_Tbl ctTable = new CT_Tbl();
            CT_TblGrid cttblgrid = ctTable.AddNewTblGrid();
            cttblgrid.AddNewGridCol().w = 123;
            cttblgrid.AddNewGridCol().w = 321;

            XWPFTable xtab = new XWPFTable(ctTable, doc);
            ClassicAssert.AreEqual(123, xtab.GetCTTbl().tblGrid.gridCol[0].w);
            ClassicAssert.AreEqual(321, xtab.GetCTTbl().tblGrid.gridCol[1].w);
        }

        [Test]
        public void TestGetText()
        {
            XWPFDocument doc = new XWPFDocument();
            CT_Tbl table = new CT_Tbl();
            CT_Row row = table.AddNewTr();
            CT_Tc cell = row.AddNewTc();
            CT_P paragraph = cell.AddNewP();
            CT_R run = paragraph.AddNewR();
            CT_Text text = run.AddNewT();
            text.Value = ("finally I can Write!");

            XWPFTable xtab = new XWPFTable(table, doc);
            ClassicAssert.AreEqual("finally I can Write!\n", xtab.Text);
        }


        [Test]
        public void TestCreateRow()
        {
            XWPFDocument doc = new XWPFDocument();

            CT_Tbl table = new CT_Tbl();
            CT_Row r1 = table.AddNewTr();
            r1.AddNewTc().AddNewP();
            r1.AddNewTc().AddNewP();
            CT_Row r2 = table.AddNewTr();
            r2.AddNewTc().AddNewP();
            r2.AddNewTc().AddNewP();
            CT_Row r3 = table.AddNewTr();
            r3.AddNewTc().AddNewP();
            r3.AddNewTc().AddNewP();

            XWPFTable xtab = new XWPFTable(table, doc);
            ClassicAssert.AreEqual(3, xtab.NumberOfRows);
            ClassicAssert.IsNotNull(xtab.GetRow(2));

            //add a new row
            xtab.CreateRow();
            ClassicAssert.AreEqual(4, xtab.NumberOfRows);

            //check number of cols
            ClassicAssert.AreEqual(2, xtab.NumberOfColumns);

            //check creation of first row
            xtab = new XWPFTable(new CT_Tbl(), doc);
            ClassicAssert.AreEqual(1, xtab.GetCTTbl().GetTrArray(0).SizeOfTcArray());
        }
        [Test]
        public void TestInsertRow()
        {
            XWPFDocument doc = new XWPFDocument();

            CT_Tbl table = new CT_Tbl();
            CT_Row r1 = table.AddNewTr();
            r1.AddNewTc().AddNewP();
            r1.AddNewTc().AddNewP();
            CT_Row r2 = table.AddNewTr();
            r2.AddNewTc().AddNewP();
            r2.AddNewTc().AddNewP();
            CT_Row r3 = table.AddNewTr();
            r3.AddNewTc().AddNewP();
            r3.AddNewTc().AddNewP();

            XWPFTable xtab = new XWPFTable(table, doc);
            ClassicAssert.AreEqual(3, xtab.NumberOfRows);
            ClassicAssert.IsNotNull(xtab.GetRow(2));

            //add a new row
            xtab.CreateRow();
            ClassicAssert.AreEqual(4, xtab.NumberOfRows);

            xtab.InsertNewTableRow(0);
            ClassicAssert.AreEqual(5, xtab.NumberOfRows);
            xtab.InsertNewTableRow(xtab.NumberOfRows);
            ClassicAssert.AreEqual(6, xtab.NumberOfRows);


        }

        [Test]
        public void TestSetGetWidth()
        {
            XWPFDocument doc = new XWPFDocument();

            CT_Tbl table = new CT_Tbl();
            table.AddNewTblPr().AddNewTblW().w = "1000";

            XWPFTable xtab = new XWPFTable(table, doc);

            ClassicAssert.AreEqual(1000, xtab.Width);

            xtab.Width = 100;
            ClassicAssert.AreEqual(100, int.Parse(table.tblPr.tblW.w));
        }

        [Test]
        public void TestGetWidthIfNotPresent()
        {
            XWPFDocument doc = new XWPFDocument();

            CT_Tbl tableWithoutWidth = new CT_Tbl();
            tableWithoutWidth.AddNewTblPr();
            tableWithoutWidth.AddNewTr().AddNewTc().AddNewP();

            XWPFTable table = new XWPFTable(tableWithoutWidth, doc);
            ClassicAssert.AreEqual(-1, table.Width);

            CT_Tbl tableWithEmptyWidth = new CT_Tbl();
            tableWithEmptyWidth.AddNewTblPr().AddNewTblW();
            tableWithEmptyWidth.AddNewTr().AddNewTc().AddNewP();

            table = new XWPFTable(tableWithEmptyWidth, doc);
            ClassicAssert.AreEqual(-1, table.Width);
        }

        [Test]
        public void TestSetGetHeight()
        {
            XWPFDocument doc = new XWPFDocument();

            CT_Tbl table = new CT_Tbl();

            XWPFTable xtab = new XWPFTable(table, doc);
            XWPFTableRow row = xtab.CreateRow();
            row.Height = (20);
            ClassicAssert.AreEqual(20, row.Height);
        }
        [Test]
        public void TestSetGetMargins()
        {
            // instantiate the following class so it'll Get picked up by
            // the XmlBean process and Added to the jar file. it's required
            // for the following XWPFTable methods.
            CT_TblCellMar ctm = new CT_TblCellMar();
            ClassicAssert.IsNotNull(ctm);
            // create a table
            XWPFDocument doc = new XWPFDocument();
            CT_Tbl ctTable = new CT_Tbl();
            XWPFTable table = new XWPFTable(ctTable, doc);
            // Set margins
            table.SetCellMargins(50, 50, 250, 450);
            // Get margin components
            int t = table.CellMarginTop;
            ClassicAssert.AreEqual(50, t);
            int l = table.CellMarginLeft;
            ClassicAssert.AreEqual(50, l);
            int b = table.CellMarginBottom;
            ClassicAssert.AreEqual(250, b);
            int r = table.CellMarginRight;
            ClassicAssert.AreEqual(450, r);
        }

        [Test]
        public void TestSetGetHBorders()
        {
            // instantiate the following classes so they'll Get picked up by
            // the XmlBean process and Added to the jar file. they are required
            // for the following XWPFTable methods.
            CT_TblBorders cttb = new CT_TblBorders();
            ClassicAssert.IsNotNull(cttb);
            ST_Border stb = new ST_Border();
            ClassicAssert.IsNotNull(stb);
            // create a table
            XWPFDocument doc = new XWPFDocument();
            CT_Tbl ctTable = new CT_Tbl();
            XWPFTable table = new XWPFTable(ctTable, doc);
            // Set inside horizontal border
            table.SetInsideHBorder(NPOI.XWPF.UserModel.XWPFTable.XWPFBorderType.SINGLE, 4, 0, "FF0000");
            // Get inside horizontal border components
            int s = table.InsideHBorderSize;
            ClassicAssert.AreEqual(4, s);
            int sp = table.InsideHBorderSpace;
            ClassicAssert.AreEqual(0, sp);
            String clr = table.InsideHBorderColor;
            ClassicAssert.AreEqual("FF0000", clr);
            NPOI.XWPF.UserModel.XWPFTable.XWPFBorderType bt = table.InsideHBorderType;
            ClassicAssert.AreEqual(NPOI.XWPF.UserModel.XWPFTable.XWPFBorderType.SINGLE, bt);
        }
        [Test]
        public void TestSetGetVBorders()
        {
            // create a table
            XWPFDocument doc = new XWPFDocument();
            CT_Tbl ctTable = new CT_Tbl();
            XWPFTable table = new XWPFTable(ctTable, doc);
            // Set inside vertical border
            table.SetInsideVBorder(NPOI.XWPF.UserModel.XWPFTable.XWPFBorderType.DOUBLE, 4, 0, "00FF00");
            // Get inside vertical border components
            NPOI.XWPF.UserModel.XWPFTable.XWPFBorderType bt = table.InsideVBorderType;
            ClassicAssert.AreEqual(NPOI.XWPF.UserModel.XWPFTable.XWPFBorderType.DOUBLE, bt);
            int sz = table.InsideVBorderSize;
            ClassicAssert.AreEqual(4, sz);
            int sp = table.InsideVBorderSpace;
            ClassicAssert.AreEqual(0, sp);
            String clr = table.InsideVBorderColor;
            ClassicAssert.AreEqual("00FF00", clr);
        }
        [Test]
        public void TestSetGetRowBandSize()
        {
            XWPFDocument doc = new XWPFDocument();
            CT_Tbl ctTable = new CT_Tbl();
            XWPFTable table = new XWPFTable(ctTable, doc);
            table.RowBandSize = 12;
            int sz = table.RowBandSize;
            ClassicAssert.AreEqual(12, sz);
        }
        [Test]
        public void TestSetGetColBandSize()
        {
            XWPFDocument doc = new XWPFDocument();
            CT_Tbl ctTable = new CT_Tbl();
            XWPFTable table = new XWPFTable(ctTable, doc);
            table.ColBandSize = 16;
            int sz = table.ColBandSize;
            ClassicAssert.AreEqual(16, sz);
        }
        [Test]
        public void TestCreateTable()
        {
            // open an empty document
            XWPFDocument doc = XWPFTestDataSamples.OpenSampleDocument("sample.docx");

            // create a table with 5 rows and 7 coloumns
            int noRows = 5;
            int noCols = 7;
            XWPFTable table = doc.CreateTable(noRows, noCols);

            // assert the table is empty
            List<XWPFTableRow> rows = table.Rows;
            ClassicAssert.AreEqual(noRows, rows.Count, "Table has less rows than requested.");
            foreach (XWPFTableRow xwpfRow in rows)
            {
                ClassicAssert.IsNotNull(xwpfRow);
                for (int i = 0; i < 7; i++)
                {
                    XWPFTableCell xwpfCell = xwpfRow.GetCell(i);
                    ClassicAssert.IsNotNull(xwpfCell);
                    ClassicAssert.AreEqual(1, xwpfCell.Paragraphs.Count, "Empty cells should not have one paragraph.");
                    xwpfCell = xwpfRow.GetCell(i);
                    ClassicAssert.AreEqual(1, xwpfCell.Paragraphs.Count, "Calling 'getCell' must not modify cells content.");
                }
            }
            doc.Package.Revert();
        }

        [Test]
        public void TestSetTableCaption()
        {
            // create a table
            XWPFDocument doc = new XWPFDocument();
            CT_Tbl ctTable = new CT_Tbl();
            XWPFTable table = new XWPFTable(ctTable, doc);

            //Set Caption
            table.TableCaption = "%TABLECAPTION%";

            //Check
            CT_String tblCaption = table.GetCTTbl().tblPr.tblCaption;
            ClassicAssert.IsNotNull(tblCaption);
            ClassicAssert.AreEqual("%TABLECAPTION%", tblCaption.val);
        }

        [Test]
        public void TestSetTableDescription()
        {
            // create a table
            XWPFDocument doc = new XWPFDocument();
            CT_Tbl ctTable = new CT_Tbl();
            XWPFTable table = new XWPFTable(ctTable, doc);

            //Set Description
            table.TableDescription = "%TABLEDESCRIPTION%";

            //Check
            CT_String tblDesc = table.GetCTTbl().tblPr.tblDescription;
            ClassicAssert.IsNotNull(tblDesc);
            ClassicAssert.AreEqual("%TABLEDESCRIPTION%", tblDesc.val);
        }

        [Test]
        public void TestReadTableCaptionAndDescription()
        {
            // open an document with table containing Table caption and Table Description
            XWPFDocument doc = XWPFTestDataSamples.OpenSampleDocument("table_properties.docx");

            //Get Table
            var table = doc.Tables[0];

            //Assert Table Caption & Description
            ClassicAssert.AreEqual("Table Title", table.TableCaption);
            ClassicAssert.AreEqual("Table Description", table.TableDescription);
        }

        [Test]
        public void TestSetGetTableAlignment() 
        {
            XWPFDocument doc = new XWPFDocument();
            XWPFTable tbl = doc.CreateTable(1, 1);
            tbl.TableAlignment = (TableRowAlign.LEFT);
            ClassicAssert.AreEqual(TableRowAlign.LEFT, tbl.TableAlignment);
            tbl.TableAlignment = (TableRowAlign.CENTER);
            ClassicAssert.AreEqual(TableRowAlign.CENTER, tbl.TableAlignment);
            tbl.TableAlignment = (TableRowAlign.RIGHT);
            ClassicAssert.AreEqual(TableRowAlign.RIGHT, tbl.TableAlignment);
            tbl.RemoveTableAlignment();
            ClassicAssert.IsNull(tbl.TableAlignment);
            try
            {
                doc.Close();
            } 
            catch (IOException e)
            {
                ClassicAssert.Fail("Unable to close doc");
            }
        }
    }
}

/* ===================================================================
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
using System.Collections.Generic;
using NUnit.Framework;using NUnit.Framework.Legacy;
using System;
using System.IO;
using NPOI.OpenXml4Net.OPC;
using NPOI.SS;
using NPOI.SS.UserModel;
using NPOI.OpenXmlFormats.Dml;
using NPOI.Util;
using NPOI.OpenXmlFormats.Dml.Spreadsheet;
using System.Text;
using System.Threading.Tasks;
using System.Xml;
using NPOI.XSSF;
using NPOI.XSSF.UserModel;
using NPOI;
using SkiaSharp;

namespace TestCases.XSSF.UserModel
{
    /**
     * @author Yegor Kozlov
     */
    [TestFixture]
    public class TestXSSFDrawing
    {
        [Test]
        public void TestRead()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("WithDrawing.xlsx");
            XSSFSheet sheet = (XSSFSheet)wb.GetSheetAt(0);
            //the sheet has one relationship and it is XSSFDrawing
            IList<POIXMLDocumentPart.RelationPart> rels = sheet.RelationParts;
            ClassicAssert.AreEqual(1, rels.Count);
            POIXMLDocumentPart.RelationPart rp = rels[0];
            ClassicAssert.IsTrue(rp.DocumentPart is XSSFDrawing);

            XSSFDrawing drawing = (XSSFDrawing)rp.DocumentPart;
            //sheet.CreateDrawingPatriarch() should return the same instance of XSSFDrawing
            ClassicAssert.AreSame(drawing, sheet.CreateDrawingPatriarch());
            String drawingId = rp.Relationship.Id;

            //there should be a relation to this Drawing in the worksheet
            ClassicAssert.IsTrue(sheet.GetCTWorksheet().IsSetDrawing());
            ClassicAssert.AreEqual(drawingId, sheet.GetCTWorksheet().drawing.id);


            List<XSSFShape> shapes = drawing.GetShapes();
            ClassicAssert.AreEqual(6, shapes.Count);

            ClassicAssert.IsTrue(shapes[(0)] is XSSFPicture);
            ClassicAssert.IsTrue(shapes[(1)] is XSSFPicture);
            ClassicAssert.IsTrue(shapes[(2)] is XSSFPicture);
            ClassicAssert.IsTrue(shapes[(3)] is XSSFPicture);
            ClassicAssert.IsTrue(shapes[(4)] is XSSFSimpleShape);
            ClassicAssert.IsTrue(shapes[(5)] is XSSFPicture);

            foreach (XSSFShape sh in shapes)
                ClassicAssert.IsNotNull(sh.GetAnchor());

            checkRewrite(wb);
            wb.Close();
        }
        [Test]
        public void TestNew()
        {
            XSSFWorkbook wb1 = new XSSFWorkbook();
            XSSFSheet sheet = (XSSFSheet)wb1.CreateSheet();
            //multiple calls of CreateDrawingPatriarch should return the same instance of XSSFDrawing
            XSSFDrawing dr1 = (XSSFDrawing)sheet.CreateDrawingPatriarch();
            XSSFDrawing dr2 = (XSSFDrawing)sheet.CreateDrawingPatriarch();
            ClassicAssert.AreSame(dr1, dr2);

            IList<POIXMLDocumentPart.RelationPart> rels = sheet.RelationParts;
            ClassicAssert.AreEqual(1, rels.Count);
            POIXMLDocumentPart.RelationPart rp = rels[0];
            ClassicAssert.IsTrue(rp.DocumentPart is XSSFDrawing);

            XSSFDrawing drawing = (XSSFDrawing)rp.DocumentPart;
            String drawingId = rp.Relationship.Id;

            //there should be a relation to this Drawing in the worksheet
            ClassicAssert.IsTrue(sheet.GetCTWorksheet().IsSetDrawing());
            ClassicAssert.AreEqual(drawingId, sheet.GetCTWorksheet().drawing.id);

            //XSSFClientAnchor anchor = new XSSFClientAnchor();

            XSSFConnector c1 = drawing.CreateConnector(new XSSFClientAnchor(0, 0, 0, 0, 0, 0, 2, 2));
            c1.LineWidth = 2.5;
            c1.LineStyle = LineStyle.DashDotSys;

            XSSFShapeGroup c2 = drawing.CreateGroup(new XSSFClientAnchor(0, 0, 0, 0, 0, 0, 5, 5));
            ClassicAssert.IsNotNull(c2);

            XSSFSimpleShape c3 = drawing.CreateSimpleShape(new XSSFClientAnchor(0, 0, 0, 0, 2, 2, 3, 4));
            c3.SetText(new XSSFRichTextString("Test String"));
            c3.SetFillColor(128, 128, 128);

            XSSFTextBox c4 = (XSSFTextBox)drawing.CreateTextbox(new XSSFClientAnchor(0, 0, 0, 0, 4, 4, 5, 6));
            XSSFRichTextString rt = new XSSFRichTextString("Test String");
            rt.ApplyFont(0, 5, wb1.CreateFont());
            rt.ApplyFont(5, 6, wb1.CreateFont());
            c4.SetText(rt);

            c4.IsNoFill = (true);

            ClassicAssert.AreEqual(4, drawing.GetCTDrawing().SizeOfTwoCellAnchorArray());

            List<XSSFShape> shapes = drawing.GetShapes();
            ClassicAssert.AreEqual(4, shapes.Count);
            ClassicAssert.IsTrue(shapes[(0)] is XSSFConnector);
            ClassicAssert.IsTrue(shapes[(1)] is XSSFShapeGroup);
            ClassicAssert.IsTrue(shapes[(2)] is XSSFSimpleShape);
            ClassicAssert.IsTrue(shapes[(3)] is XSSFSimpleShape);

            // Save and re-load it
            XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb1) as XSSFWorkbook;
            wb1.Close();

            sheet = wb2.GetSheetAt(0) as XSSFSheet;

            // Check
            dr1 = sheet.CreateDrawingPatriarch() as XSSFDrawing;
            CT_Drawing ctDrawing = dr1.GetCTDrawing();

            // Connector, shapes and text boxes are all two cell anchors
            ClassicAssert.AreEqual(0, ctDrawing.SizeOfAbsoluteAnchorArray());
            ClassicAssert.AreEqual(0, ctDrawing.SizeOfOneCellAnchorArray());
            ClassicAssert.AreEqual(4, ctDrawing.SizeOfTwoCellAnchorArray());

            shapes = dr1.GetShapes();
            ClassicAssert.AreEqual(4, shapes.Count);
            ClassicAssert.IsTrue(shapes[0] is XSSFConnector);
            ClassicAssert.IsTrue(shapes[1] is XSSFShapeGroup);
            ClassicAssert.IsTrue(shapes[2] is XSSFSimpleShape);
            ClassicAssert.IsTrue(shapes[3] is XSSFSimpleShape); //

            // Ensure it got the right namespaces
            //String xml = ctDrawing.ToString();
            //ClassicAssert.IsTrue(xml.Contains("xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\""));
            //ClassicAssert.IsTrue(xml.Contains("xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\""));

            checkRewrite(wb2);
            wb2.Close();
        }
        [Test]
        public void TestMultipleDrawings()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            for (int i = 0; i < 3; i++)
            {
                XSSFSheet sheet = (XSSFSheet)wb.CreateSheet();
                XSSFDrawing drawing = (XSSFDrawing)sheet.CreateDrawingPatriarch();
                ClassicAssert.IsNotNull(drawing);
            }
            OPCPackage pkg = wb.Package;
            try
            {
                ClassicAssert.AreEqual(3, pkg.GetPartsByContentType(XSSFRelation.DRAWINGS.ContentType).Count);
                checkRewrite(wb);
            }
            finally
            {
                
            }
            wb.Close();
        }
        [Test]
        public void TestClone()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("WithDrawing.xlsx");
            XSSFSheet sheet1 = wb.GetSheetAt(0) as XSSFSheet;

            XSSFSheet sheet2 = wb.CloneSheet(0) as XSSFSheet;

            //the source sheet has one relationship and it is XSSFDrawing
            IList<POIXMLDocumentPart> rels1 = sheet1.GetRelations();
            ClassicAssert.AreEqual(1, rels1.Count);
            ClassicAssert.IsTrue(rels1[(0)] is XSSFDrawing);

            IList<POIXMLDocumentPart> rels2 = sheet2.GetRelations();
            ClassicAssert.AreEqual(1, rels2.Count);
            ClassicAssert.IsTrue(rels2[(0)] is XSSFDrawing);

            XSSFDrawing drawing1 = (XSSFDrawing)rels1[0];
            XSSFDrawing drawing2 = (XSSFDrawing)rels2[0];
            ClassicAssert.AreNotSame(drawing1, drawing2);  // Drawing2 is a clone of Drawing1

            List<XSSFShape> shapes1 = drawing1.GetShapes();
            List<XSSFShape> shapes2 = drawing2.GetShapes();
            ClassicAssert.AreEqual(shapes1.Count, shapes2.Count);

            for (int i = 0; i < shapes1.Count; i++)
            {
                XSSFShape sh1 = (XSSFShape)shapes1[(i)];
                XSSFShape sh2 = (XSSFShape)shapes2[i];

                ClassicAssert.IsTrue(sh1.GetType() == sh2.GetType());
                ClassicAssert.AreEqual(sh1.GetShapeProperties().ToString(), sh2.GetShapeProperties().ToString());
            }

            checkRewrite(wb);
            wb.Close();
        }

        /**
         * ensure that rich text attributes defined in a XSSFRichTextString
         * are passed to XSSFSimpleShape.
         *
         * See Bugzilla 52219.
         */
        [Test]
        public void TestRichText()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            XSSFSheet sheet = wb.CreateSheet() as XSSFSheet;
            XSSFDrawing Drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;

            XSSFTextBox shape = Drawing.CreateTextbox(new XSSFClientAnchor(0, 0, 0, 0, 2, 2, 3, 4)) as XSSFTextBox;
            XSSFRichTextString rt = new XSSFRichTextString("Test String");

            XSSFFont font = wb.CreateFont() as XSSFFont;
            font.SetColor(new XSSFColor(new SKColor(0, 128, 128), wb.GetStylesSource().IndexedColors));
            font.IsItalic = (true);
            font.IsBold = (true);
            font.Underline = FontUnderlineType.Single;
            rt.ApplyFont(font);

            shape.SetText(rt);

            CT_TextParagraph pr = shape.GetCTShape().txBody.p[0];
            ClassicAssert.AreEqual(1, pr.SizeOfRArray());

            CT_TextCharacterProperties rPr = pr.r[0].rPr;
            ClassicAssert.AreEqual(true, rPr.b);
            ClassicAssert.AreEqual(true, rPr.i);
            ClassicAssert.AreEqual(ST_TextUnderlineType.sng, rPr.u);
            ClassicAssert.IsTrue(Arrays.Equals(
                    new byte[] { 0, (byte)128, (byte)128 },
                    rPr.solidFill.srgbClr.val));

            checkRewrite(wb);
            wb.Close();
        }

        /**
         * Regression test: the txBody element of a spreadsheet shape must be written
         * in the "xdr" namespace, not "a", otherwise Excel stops rendering the text.
         */
        [Test]
        public void TestTextShapeTxBodyNamespace()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            XSSFSheet sheet = wb.CreateSheet() as XSSFSheet;
            XSSFDrawing drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;
            XSSFSimpleShape shape = drawing.CreateSimpleShape(new XSSFClientAnchor(0, 0, 0, 0, 2, 2, 3, 4));
            shape.SetText(new XSSFRichTextString("Test"));

            string tmpFile = Path.GetTempFileName();
            try
            {
                using (FileStream fs = new FileStream(tmpFile, FileMode.Create, FileAccess.Write))
                    wb.Write(fs);
                using (OPCPackage pkg = OPCPackage.Open(tmpFile))
                {
                    foreach (var part in pkg.GetPartsByContentType(XSSFRelation.DRAWINGS.ContentType))
                    {
                        using (Stream s = part.GetInputStream())
                        using (StreamReader reader = new StreamReader(s, Encoding.UTF8))
                        {
                            string xml = reader.ReadToEnd();
                            ClassicAssert.IsTrue(xml.Contains("<xdr:txBody>"), "expected <xdr:txBody> in drawing.xml but got: " + xml);
                            ClassicAssert.IsFalse(xml.Contains("<a:txBody>"), "found <a:txBody> with wrong namespace in drawing.xml: " + xml);
                        }
                    }
                }
            }
            finally
            {
                File.Delete(tmpFile);
            }
            wb.Close();
        }

        /**
         *  Test that anchor is not null when Reading shapes from existing Drawings
         */
        [Test]
        public void TestReadAnchors()
        {
            XSSFWorkbook wb1 = new XSSFWorkbook();
            XSSFSheet sheet = wb1.CreateSheet() as XSSFSheet;
            XSSFDrawing Drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;

            XSSFClientAnchor anchor1 = new XSSFClientAnchor(0, 0, 0, 0, 2, 2, 3, 4);
            XSSFShape shape1 = Drawing.CreateTextbox(anchor1) as XSSFShape;
            ClassicAssert.IsNotNull(shape1);

            XSSFClientAnchor anchor2 = new XSSFClientAnchor(0, 0, 0, 0, 2, 2, 3, 5);
            XSSFShape shape2 = Drawing.CreateTextbox(anchor2) as XSSFShape;
            ClassicAssert.IsNotNull(shape2);

            int pictureIndex = wb1.AddPicture(new byte[] { }, XSSFWorkbook.PICTURE_TYPE_PNG);
            XSSFClientAnchor anchor3 = new XSSFClientAnchor(0, 0, 0, 0, 2, 2, 3, 6);
            XSSFShape shape3 = Drawing.CreatePicture(anchor3, pictureIndex) as XSSFShape;
            ClassicAssert.IsNotNull(shape3);

            XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb1);
            wb1.Close();
            sheet = wb2.GetSheetAt(0) as XSSFSheet;
            Drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;
            List<XSSFShape> shapes = Drawing.GetShapes();
            ClassicAssert.AreEqual(3, shapes.Count);
            ClassicAssert.AreEqual(shapes[0].GetAnchor(), anchor1);
            ClassicAssert.AreEqual(shapes[1].GetAnchor(), anchor2);
            ClassicAssert.AreEqual(shapes[2].GetAnchor(), anchor3);

            checkRewrite(wb2);
            wb2.Close();
        }

        [Test]
        public void TestAbsoluteAnchor()
        {
            using XSSFWorkbook wb1 = XSSFTestDataSamples.OpenSampleWorkbook("absolute-anchor-over-empty-sheet.xlsx");
            using XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb1);

            foreach(XSSFWorkbook wb in new[] { wb1, wb2 })
            {
                XSSFDrawing drawing = wb.GetSheetAt(0).DrawingPatriarch as XSSFDrawing;
                List<XSSFShape> shapes = drawing.GetShapes();
                ClassicAssert.AreEqual(1, shapes.Count);

                IClientAnchor anchor = (IClientAnchor)shapes[0].GetAnchor();
                ClassicAssert.AreEqual(3, anchor.Col1);
                ClassicAssert.AreEqual(38, anchor.Row1);
                ClassicAssert.AreEqual(18, anchor.Col2);
                ClassicAssert.AreEqual(80, anchor.Row2);
            }
        }

        [Test]
        public void TestAbsoluteAnchorOverRowsWithoutHeight()
        {
            using XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("absolute-anchor-over-empty-sheet.xlsx");
            XSSFSheet sheet = (XSSFSheet)wb.GetSheetAt(0);
            sheet.DefaultRowHeightInPoints = 0;
            IClientAnchor anchor = (IClientAnchor)sheet.GetDrawingPatriarch().GetShapes()[0].GetAnchor();

            Task<int> row2 = Task.Run(() => anchor.Row2);
            ClassicAssert.IsTrue(row2.Wait(TimeSpan.FromSeconds(30)), "The search for the last row did not end");
            ClassicAssert.AreEqual(SpreadsheetVersion.EXCEL2007.LastRowIndex, row2.Result);
        }

        [Test]
        public void TestGroupInAbsoluteAnchor()
        {
            using XSSFWorkbook wb1 = new XSSFWorkbook();
            XSSFDrawing drawing = wb1.CreateSheet().CreateDrawingPatriarch() as XSSFDrawing;
            XSSFShapeGroup group = drawing.CreateGroup(new XSSFClientAnchor(0, 0, 0, 0, 1, 1, 10, 10));
            group.CreateSimpleShape(new XSSFChildAnchor(0, 0, 100, 100));

            List<IEG_Anchor> anchors = drawing.GetCTDrawing().CellAnchors;
            anchors.Clear();
            anchors.Add(new CT_AbsoluteCellAnchor
            {
                pos = new CT_Point2D { x = 1000000, y = 500000 },
                ext = new CT_PositiveSize2D { cx = 3000000, cy = 2000000 },
                groupShape = group.GetCTGroupShape()
            });

            using XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb1);
            drawing = wb2.GetSheetAt(0).DrawingPatriarch as XSSFDrawing;
            ClassicAssert.AreEqual(1, drawing.GetCTDrawing().SizeOfAbsoluteAnchorArray());
            XSSFShapeGroup groupBack = (XSSFShapeGroup)drawing.GetShapes()[0];
            XSSFShape shape = drawing.GetShapes(groupBack)[0];

            foreach(XSSFShape s in new[] { groupBack, shape })
            {
                XSSFClientAnchor anchor = (XSSFClientAnchor)s.GetAnchor();
                ClassicAssert.AreEqual(1000000, anchor.Position.x);
                ClassicAssert.AreEqual(500000, anchor.Position.y);
                ClassicAssert.AreEqual(3000000, anchor.Size.cx);
                ClassicAssert.AreEqual(2000000, anchor.Size.cy);
            }
        }

        [Test]
        public void TestAlternateContentWithAbsoluteAnchor()
        {
            const string shape = "<xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"Shape 1\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>";
            const string position = "<xdr:pos x=\"1\" y=\"2\"/><xdr:ext cx=\"3\" cy=\"4\"/>";
            const string choice = "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">" +
                "<mc:Choice xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" Requires=\"a14\">{0}</mc:Choice></mc:AlternateContent>";
            string inside = "<xdr:absoluteAnchor>" + position + string.Format(choice, shape) + "<xdr:clientData/></xdr:absoluteAnchor>";
            string outside = string.Format(choice, "<xdr:absoluteAnchor>" + position + shape + "<xdr:clientData/></xdr:absoluteAnchor>");

            foreach(string content in new[] { inside, outside })
            {
                XmlDocument xml = SaveDrawing("<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\">" + content + "</xdr:wsDr>");
                XmlNode anchor = xml.SelectSingleNode("//xdr:absoluteAnchor", POIXMLDocumentPart.NamespaceManager);

                ClassicAssert.AreEqual("1", anchor.SelectSingleNode("xdr:pos/@x", POIXMLDocumentPart.NamespaceManager).Value);
                ClassicAssert.AreEqual("4", anchor.SelectSingleNode("xdr:ext/@cy", POIXMLDocumentPart.NamespaceManager).Value);
                ClassicAssert.AreEqual(1, anchor.SelectNodes(".//xdr:sp", POIXMLDocumentPart.NamespaceManager).Count);
            }
        }

        private static XmlDocument SaveDrawing(string content)
        {
            XmlDocument xml = new XmlDocument();
            xml.LoadXml(content);
            using MemoryStream stream = new MemoryStream();
            CT_Drawing.Parse(xml, POIXMLDocumentPart.NamespaceManager).Save(stream);
            XmlDocument saved = new XmlDocument();
            saved.LoadXml(Encoding.UTF8.GetString(stream.ToArray()));
            return saved;
        }

        /**
         * ensure that font and color rich text attributes defined in a XSSFRichTextString
         * are passed to XSSFSimpleShape.
         *
         * See Bugzilla 54969.
         */

        [Test]
        public void TestRichTextFontAndColor()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            XSSFSheet sheet = wb.CreateSheet() as XSSFSheet;
            XSSFDrawing Drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;

            XSSFTextBox shape = Drawing.CreateTextbox(new XSSFClientAnchor(0, 0, 0, 0, 2, 2, 3, 4)) as XSSFTextBox;
            XSSFRichTextString rt = new XSSFRichTextString("Test String");

            XSSFFont font = wb.CreateFont() as XSSFFont;
            font.SetColor(new XSSFColor(new SKColor(0, 128, 128), wb.GetStylesSource().IndexedColors));
            font.FontName = ("Arial");
            rt.ApplyFont(font);

            shape.SetText(rt);

            CT_TextParagraph pr = shape.GetCTShape().txBody.GetPArray(0);
            ClassicAssert.AreEqual(1, pr.SizeOfRArray());

            CT_TextCharacterProperties rPr = pr.GetRArray(0).rPr;
            ClassicAssert.AreEqual("Arial", rPr.latin.typeface);
            ClassicAssert.IsTrue(Arrays.Equals(
                    new byte[] { 0, (byte)128, (byte)128 },
                    rPr.solidFill.srgbClr.val));

            checkRewrite(wb);
            wb.Close();
        }

        ///**
        // * Test SetText single paragraph to ensure backwards compatibility
        // */
        [Test]
        public void TestSetTextSingleParagraph()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            XSSFSheet sheet = wb.CreateSheet() as XSSFSheet;
            XSSFDrawing drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;

            XSSFTextBox shape = drawing.CreateTextbox(new XSSFClientAnchor(0, 0, 0, 0, 2, 2, 3, 4));
            XSSFRichTextString rt = new XSSFRichTextString("Test String");

            XSSFFont font = wb.CreateFont() as XSSFFont;
            font.SetColor(new XSSFColor(new SKColor(0, 255, 255), wb.GetStylesSource().IndexedColors));
            font.FontName = ("Arial");
            rt.ApplyFont(font);

            shape.SetText(rt);

            List<XSSFTextParagraph> paras = shape.TextParagraphs;
            ClassicAssert.AreEqual(1, paras.Count);
            ClassicAssert.AreEqual("Test String", paras[0].Text);

            List<XSSFTextRun> runs = paras[0].TextRuns;
            ClassicAssert.AreEqual(1, runs.Count);
            ClassicAssert.AreEqual("Arial", runs[0].FontFamily);

            var clr = runs[0].FontColor;
            ClassicAssert.IsTrue(Arrays.Equals(
                    new int[] { 0, 255, 255 },
                    new int[] { clr.Red, clr.Green, clr.Blue }));

            checkRewrite(wb);
            wb.Close();
        }

        ///**
        // * Test AddNewTextParagraph 
        // */
        [Test]
        public void TestAddNewTextParagraph()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            XSSFSheet sheet = wb.CreateSheet() as XSSFSheet;
            XSSFDrawing drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;

            XSSFTextBox shape = drawing.CreateTextbox(new XSSFClientAnchor(0, 0, 0, 0, 2, 2, 3, 4));

            XSSFTextParagraph para = shape.AddNewTextParagraph();
            para.AddNewTextRun().Text = ("Line 1");

            List<XSSFTextParagraph> paras = shape.TextParagraphs;
            ClassicAssert.AreEqual(2, paras.Count);	// this should be 2 as XSSFSimpleShape Creates a default paragraph (no text), and then we add a string to that.

            List<XSSFTextRun> runs = para.TextRuns;
            ClassicAssert.AreEqual(1, runs.Count);
            ClassicAssert.AreEqual("Line 1", runs[0].Text);

            checkRewrite(wb);
            wb.Close();
        }

        ///**
        // * Test AddNewTextParagraph using RichTextString
        // */
        [Test]
        public void TestAddNewTextParagraphWithRTS()
        {
            XSSFWorkbook wb1 = new XSSFWorkbook();
            XSSFSheet sheet = wb1.CreateSheet() as XSSFSheet;
            XSSFDrawing drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;

            XSSFTextBox shape = drawing.CreateTextbox(new XSSFClientAnchor(0, 0, 0, 0, 2, 2, 3, 4));
            XSSFRichTextString rt = new XSSFRichTextString("Test Rich Text String");

            XSSFFont font = wb1.CreateFont() as XSSFFont;
            font.SetColor(new XSSFColor(new SKColor(0, 255, 255), wb1.GetStylesSource().IndexedColors));
            font.FontName = ("Arial");
            rt.ApplyFont(font);

            XSSFFont midfont = wb1.CreateFont() as XSSFFont;
            midfont.SetColor(new XSSFColor(new SKColor(0, 255, 0), wb1.GetStylesSource().IndexedColors));
            rt.ApplyFont(5, 14, midfont);	// Set the text "Rich Text" to be green and the default font

            XSSFTextParagraph para = shape.AddNewTextParagraph(rt);

            // Save and re-load it
            XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb1) as XSSFWorkbook;
            wb1.Close();
            sheet = wb2.GetSheetAt(0) as XSSFSheet;

            // Check
            drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;

            List<XSSFShape> shapes = drawing.GetShapes();
            ClassicAssert.AreEqual(1, shapes.Count);
            ClassicAssert.IsTrue(shapes[0] is XSSFSimpleShape);

            XSSFSimpleShape sshape = (XSSFSimpleShape)shapes[0];

            List<XSSFTextParagraph> paras = sshape.TextParagraphs;
            ClassicAssert.AreEqual(2, paras.Count);	// this should be 2 as XSSFSimpleShape Creates a default paragraph (no text), and then we add a string to that.  

            List<XSSFTextRun> runs = para.TextRuns;
            ClassicAssert.AreEqual(3, runs.Count);

            // first run properties
            ClassicAssert.AreEqual("Test ", runs[0].Text);
            ClassicAssert.AreEqual("Arial", runs[0].FontFamily);

            var clr = runs[0].FontColor;
            ClassicAssert.IsTrue(Arrays.Equals(
                    new int[] { 0, 255, 255 },
                    new int[] { clr.Red, clr.Green, clr.Blue }));

            // second run properties        
            ClassicAssert.AreEqual("Rich Text", runs[1].Text);
            ClassicAssert.AreEqual(XSSFFont.DEFAULT_FONT_NAME, runs[1].FontFamily);

            clr = runs[1].FontColor;
            ClassicAssert.IsTrue(Arrays.Equals(
                    new int[] { 0, 255, 0 },
                    new int[] { clr.Red, clr.Green, clr.Blue }));

            // third run properties
            ClassicAssert.AreEqual(" String", runs[2].Text);
            ClassicAssert.AreEqual("Arial", runs[2].FontFamily);
            clr = runs[2].FontColor;
            ClassicAssert.IsTrue(Arrays.Equals(
                    new int[] { 0, 255, 255 },
                    new int[] { clr.Red, clr.Green, clr.Blue }));

            checkRewrite(wb2);
            wb2.Close();
        }

        ///**
        // * Test add multiple paragraphs and retrieve text
        // */
        [Test]
        public void TestAddMultipleParagraphs()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            XSSFSheet sheet = wb.CreateSheet() as XSSFSheet;
            XSSFDrawing Drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing; ;

            XSSFTextBox shape = Drawing.CreateTextbox(new XSSFClientAnchor(0, 0, 0, 0, 2, 2, 3, 4));

            XSSFTextParagraph para = shape.AddNewTextParagraph();
            para.AddNewTextRun().Text = ("Line 1");

            para = shape.AddNewTextParagraph();
            para.AddNewTextRun().Text = ("Line 2");

            para = shape.AddNewTextParagraph();
            para.AddNewTextRun().Text = ("Line 3");

            List<XSSFTextParagraph> paras = shape.TextParagraphs;
            ClassicAssert.AreEqual(4, paras.Count);	// this should be 4 as XSSFSimpleShape Creates a default paragraph (no text), and then we Added 3 paragraphs
            ClassicAssert.AreEqual("Line 1\nLine 2\nLine 3", shape.Text);

            checkRewrite(wb);
            wb.Close();
        }

        ///**
        // * Test Setting the text, then Adding multiple paragraphs and retrieve text
        // */
        [Test]
        public void TestSetAddMultipleParagraphs()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            XSSFSheet sheet = wb.CreateSheet() as XSSFSheet;
            XSSFDrawing Drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing; ;

            XSSFTextBox shape = Drawing.CreateTextbox(new XSSFClientAnchor(0, 0, 0, 0, 2, 2, 3, 4));

            shape.SetText("Line 1");

            XSSFTextParagraph para = shape.AddNewTextParagraph();
            para.AddNewTextRun().Text = ("Line 2");

            para = shape.AddNewTextParagraph();
            para.AddNewTextRun().Text = ("Line 3");

            List<XSSFTextParagraph> paras = shape.TextParagraphs;
            ClassicAssert.AreEqual(3, paras.Count);	// this should be 3 as we overwrote the default paragraph with SetText, then Added 2 new paragraphs
            ClassicAssert.AreEqual("Line 1\nLine 2\nLine 3", shape.Text);

            checkRewrite(wb);
            wb.Close();
        }

        ///**
        // * Test Reading text from a textbox in an existing file
        // */
        [Test]
        public void TestReadTextBox()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("WithDrawing.xlsx");
            XSSFSheet sheet = wb.GetSheetAt(0) as XSSFSheet;
            //the sheet has one relationship and it is XSSFDrawing
            IList<POIXMLDocumentPart.RelationPart> rels = sheet.RelationParts;
            ClassicAssert.AreEqual(1, rels.Count);
            POIXMLDocumentPart.RelationPart rp = rels[0];
            ClassicAssert.IsTrue(rp.DocumentPart is XSSFDrawing);

            XSSFDrawing drawing = (XSSFDrawing)rp.DocumentPart;
            //sheet.CreateDrawingPatriarch() should return the same instance of XSSFDrawing
            ClassicAssert.AreSame(drawing, sheet.CreateDrawingPatriarch());
            String drawingId = rp.Relationship.Id;

            //there should be a relation to this Drawing in the worksheet
            ClassicAssert.IsTrue(sheet.GetCTWorksheet().IsSetDrawing());
            ClassicAssert.AreEqual(drawingId, sheet.GetCTWorksheet().drawing.id);

            List<XSSFShape> shapes = drawing.GetShapes();
            ClassicAssert.AreEqual(6, shapes.Count);

            ClassicAssert.IsTrue(shapes[4] is XSSFSimpleShape);

            XSSFSimpleShape textbox = (XSSFSimpleShape)shapes[4];
            ClassicAssert.AreEqual("Sheet with various pictures\n(jpeg, png, wmf, emf and pict)", textbox.Text);

            checkRewrite(wb);
            wb.Close();
        }


        ///**
        // * Test Reading multiple paragraphs from a textbox in an existing file
        // */
        [Test]
        public void TestReadTextBoxParagraphs()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("WithTextBox.xlsx");
            XSSFSheet sheet = wb.GetSheetAt(0) as XSSFSheet;
            //the sheet has one relationship and it is XSSFDrawing
            IList<POIXMLDocumentPart.RelationPart> rels = sheet.RelationParts;
            ClassicAssert.AreEqual(1, rels.Count);
            POIXMLDocumentPart.RelationPart rp = rels[0];
            ClassicAssert.IsTrue(rp.DocumentPart is XSSFDrawing);

            XSSFDrawing drawing = (XSSFDrawing)rp.DocumentPart;

            //sheet.CreateDrawingPatriarch() should return the same instance of XSSFDrawing
            ClassicAssert.AreSame(drawing, sheet.CreateDrawingPatriarch());
            String drawingId = rp.Relationship.Id;

            //there should be a relation to this Drawing in the worksheet
            ClassicAssert.IsTrue(sheet.GetCTWorksheet().IsSetDrawing());
            ClassicAssert.AreEqual(drawingId, sheet.GetCTWorksheet().drawing.id);

            List<XSSFShape> shapes = drawing.GetShapes();
            ClassicAssert.AreEqual(1, shapes.Count);

            ClassicAssert.IsTrue(shapes[0] is XSSFSimpleShape);

            XSSFSimpleShape textbox = (XSSFSimpleShape)shapes[0];

            List<XSSFTextParagraph> paras = textbox.TextParagraphs;
            ClassicAssert.AreEqual(3, paras.Count);

            ClassicAssert.AreEqual("Line 2", paras[1].Text);	// check content of second paragraph

            ClassicAssert.AreEqual("Line 1\nLine 2\nLine 3", textbox.Text);	// check content of entire textbox

            // check attributes of paragraphs
            ClassicAssert.AreEqual(TextAlign.LEFT, paras[0].TextAlign);
            ClassicAssert.AreEqual(TextAlign.CENTER, paras[1].TextAlign);
            ClassicAssert.AreEqual(TextAlign.RIGHT, paras[2].TextAlign);

            var clr = paras[0].TextRuns[0].FontColor;
            ClassicAssert.IsTrue(Arrays.Equals(
                    new int[] { 255, 0, 0 },
                    new int[] { clr.Red, clr.Green, clr.Blue }));

            clr = paras[1].TextRuns[0].FontColor;
            ClassicAssert.IsTrue(Arrays.Equals(
                    new int[] { 0, 255, 0 },
                    new int[] { clr.Red, clr.Green, clr.Blue }));

            clr = paras[2].TextRuns[0].FontColor;
            ClassicAssert.IsTrue(Arrays.Equals(
                    new int[] { 0, 0, 255 },
                    new int[] { clr.Red, clr.Green, clr.Blue }));

            checkRewrite(wb);
            wb.Close();
        }

        /**
         * Test Adding and Reading back paragraphs as bullet points
         */
        [Test]
        public void TestAddBulletParagraphs()
        {

            XSSFWorkbook wb1 = new XSSFWorkbook();
            XSSFSheet sheet = wb1.CreateSheet() as XSSFSheet;
            XSSFDrawing drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;

            XSSFTextBox shape = drawing.CreateTextbox(new XSSFClientAnchor(0, 0, 0, 0, 2, 2, 10, 20));

            String paraString1 = "A normal paragraph";
            String paraString2 = "First bullet";
            String paraString3 = "Second bullet (level 1)";
            String paraString4 = "Third bullet";
            String paraString5 = "Another normal paragraph";
            String paraString6 = "First numbered bullet";
            String paraString7 = "Second bullet (level 1)";
            String paraString8 = "Third bullet (level 1)";
            String paraString9 = "Fourth bullet (level 1)";
            String paraString10 = "Fifth Bullet";

            XSSFTextParagraph para = shape.AddNewTextParagraph(paraString1);
            ClassicAssert.IsNotNull(para);
            para = shape.AddNewTextParagraph(paraString2);
            para.SetBullet(true);

            para = shape.AddNewTextParagraph(paraString3);
            para.SetBullet(true);
            para.Level = (1);

            para = shape.AddNewTextParagraph(paraString4);
            para.SetBullet(true);

            para = shape.AddNewTextParagraph(paraString5);
            ClassicAssert.IsNotNull(para);
            para = shape.AddNewTextParagraph(paraString6);
            para.SetBullet(ListAutoNumber.ARABIC_PERIOD);

            para = shape.AddNewTextParagraph(paraString7);
            para.SetBullet(ListAutoNumber.ARABIC_PERIOD, 3);
            para.Level = (1);

            para = shape.AddNewTextParagraph(paraString8);
            para.SetBullet(ListAutoNumber.ARABIC_PERIOD, 3);
            para.Level = (1);

            para = shape.AddNewTextParagraph("");
            para.SetBullet(ListAutoNumber.ARABIC_PERIOD, 3);
            para.Level = (1);

            para = shape.AddNewTextParagraph(paraString9);
            para.SetBullet(ListAutoNumber.ARABIC_PERIOD, 3);
            para.Level = (1);

            para = shape.AddNewTextParagraph(paraString10);
            para.SetBullet(ListAutoNumber.ARABIC_PERIOD);

            // Save and re-load it
            XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb1);
            sheet = wb2.GetSheetAt(0) as XSSFSheet;

            // Check
            drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;

            List<XSSFShape> shapes = drawing.GetShapes();
            ClassicAssert.AreEqual(1, shapes.Count);
            ClassicAssert.IsTrue(shapes[0] is XSSFSimpleShape);

            XSSFSimpleShape sshape = (XSSFSimpleShape)shapes[0];

            List<XSSFTextParagraph> paras = sshape.TextParagraphs;
            ClassicAssert.AreEqual(12, paras.Count);  // this should be 12 as XSSFSimpleShape Creates a default paragraph (no text), and then we Added to that

            StringBuilder builder = new StringBuilder();

            builder.Append(paraString1);
            builder.Append("\n");
            builder.Append("\u2022 ");
            builder.Append(paraString2);
            builder.Append("\n");
            builder.Append("\t\u2022 ");
            builder.Append(paraString3);
            builder.Append("\n");
            builder.Append("\u2022 ");
            builder.Append(paraString4);
            builder.Append("\n");
            builder.Append(paraString5);
            builder.Append("\n");
            builder.Append("1. ");
            builder.Append(paraString6);
            builder.Append("\n");
            builder.Append("\t3. ");
            builder.Append(paraString7);
            builder.Append("\n");
            builder.Append("\t4. ");
            builder.Append(paraString8);
            builder.Append("\n");
            builder.Append("\t");   // should be empty
            builder.Append("\n");
            builder.Append("\t5. ");
            builder.Append(paraString9);
            builder.Append("\n");
            builder.Append("2. ");
            builder.Append(paraString10);

            ClassicAssert.AreEqual(builder.ToString(), sshape.Text);

            checkRewrite(wb2);
            wb2.Close();
        }

        ///**
        // * Test Reading bullet numbering from a textbox in an existing file
        // */
        [Test]
        public void TestReadTextBox2()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("WithTextBox2.xlsx");
            XSSFSheet sheet = wb.GetSheetAt(0) as XSSFSheet;
            XSSFDrawing drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;
            List<XSSFShape> shapes = drawing.GetShapes();
            XSSFSimpleShape textbox = (XSSFSimpleShape)shapes[0];
            String extracted = textbox.Text;
            StringBuilder sb = new StringBuilder();
            sb.Append("1. content1A\n");
            sb.Append("\t1. content1B\n");
            sb.Append("\t2. content2B\n");
            sb.Append("\t3. content3B\n");
            sb.Append("2. content2A\n");
            sb.Append("\t3. content2BStartAt3\n");
            sb.Append("\t\n\t\n\t");
            sb.Append("4. content2BStartAt3Incremented\n");
            sb.Append("\t\n\t\n\t\n\t");

            ClassicAssert.AreEqual(sb.ToString(), extracted);

            checkRewrite(wb);
            wb.Close();
        }

        [Test]
        public void TestXSSFSimpleShapeCausesNPE56514()
        {
            XSSFWorkbook wb1 = XSSFTestDataSamples.OpenSampleWorkbook("56514.xlsx");
            XSSFSheet sheet = wb1.GetSheetAt(0) as XSSFSheet;
            XSSFDrawing drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;
            List<XSSFShape> shapes = drawing.GetShapes();
            ClassicAssert.AreEqual(4, shapes.Count);

            XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb1) as XSSFWorkbook;
            wb1.Close();
            sheet = wb2.GetSheetAt(0) as XSSFSheet;
            drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;
            shapes = drawing.GetShapes();
            ClassicAssert.AreEqual(4, shapes.Count);
            wb2.Close();
        }


        [Test]
        public void TestBug56835CellComment()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            try
            {
                XSSFSheet sheet = wb.CreateSheet() as XSSFSheet;
                XSSFDrawing Drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;

                // first comment works
                IClientAnchor anchor = new XSSFClientAnchor(1, 1, 2, 2, 3, 3, 4, 4);
                XSSFComment comment = Drawing.CreateCellComment(anchor) as XSSFComment;
                ClassicAssert.IsNotNull(comment);

                try
                {
                    Drawing.CreateCellComment(anchor);
                    Assert.Fail("Should fail if we try to add the same comment for the same cell");
                }
                catch (ArgumentException )
                {
                    // expected
                }
            }
            finally
            {
                wb.Close();
            }
        }

        [Test]
        public void TestGroupShape()
        {

            XSSFWorkbook wb1 = new XSSFWorkbook();
            XSSFSheet sheet = wb1.CreateSheet() as XSSFSheet;
            XSSFDrawing drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;

            XSSFSimpleShape s0 = drawing.CreateSimpleShape((XSSFClientAnchor)drawing.CreateAnchor(0, 0, Units.PixelToEMU(30), Units.PixelToEMU(30), 1, 1, 10, 10));
            s0.ShapeType = (int)ShapeTypes.Rectangle;
            s0.SetLineStyleColor(100, 0, 0);

            XSSFShapeGroup g1 = drawing.CreateGroup((XSSFClientAnchor)drawing.CreateAnchor(0, 0, 300, 300, 1, 1, 10, 10));
            CT_GroupTransform2D xfrmG1 = g1.GetCTGroupShape().grpSpPr.xfrm;

            XSSFSimpleShape s1 = g1.CreateSimpleShape(new XSSFChildAnchor(
                (int)(xfrmG1.chExt.cx*0.1),
                (int)(xfrmG1.chExt.cy*0.1),
                (int)(xfrmG1.chExt.cx*0.9),
                (int)(xfrmG1.chExt.cy*0.9)
            ));
            s1.ShapeType = (int) ShapeTypes.Rectangle;
            s1.SetLineStyleColor(0, 100, 0);

            XSSFShapeGroup g2 = g1.CreateGroup(new XSSFChildAnchor(
                (int)(xfrmG1.chExt.cx*0.2),
                (int)(xfrmG1.chExt.cy*0.2),
                (int)(xfrmG1.chExt.cx*0.8),
                (int)(xfrmG1.chExt.cy*0.8)
            ));
            CT_GroupTransform2D xfrmG2 = g2.GetCTGroupShape().grpSpPr.xfrm;

            XSSFSimpleShape s2 = g2.CreateSimpleShape(new XSSFChildAnchor(
                (int)(xfrmG2.chExt.cx*0.1),
                (int)(xfrmG2.chExt.cy*0.1),
                (int)(xfrmG2.chExt.cx*0.9),
                (int)(xfrmG2.chExt.cy*0.9)
            ));
            s2.ShapeType = (int) ShapeTypes.Rectangle;
            s2.SetLineStyleColor(0, 0, 100);

            XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb1);
            wb1.Close();

            XSSFDrawing draw = wb2.GetSheetAt(0).DrawingPatriarch as XSSFDrawing;
            List<XSSFShape> shapes = draw.GetShapes();
            ClassicAssert.AreEqual(2, shapes.Count);
            ClassicAssert.IsTrue(shapes[0] is XSSFSimpleShape);
            ClassicAssert.IsTrue(shapes[1] is XSSFShapeGroup);
            shapes = draw.GetShapes((XSSFShapeGroup) shapes[1]);
            ClassicAssert.AreEqual(2, shapes.Count);
            ClassicAssert.IsTrue(shapes[0] is XSSFSimpleShape);
            ClassicAssert.IsTrue(shapes[1] is XSSFShapeGroup);
            shapes = draw.GetShapes((XSSFShapeGroup) shapes[1]);
            ClassicAssert.AreEqual(1, shapes.Count);
            ClassicAssert.IsTrue(shapes[0] is XSSFSimpleShape);

            wb2.Close();
        }

        // a slicer, as written by Excel; the prefix in Requires is not used in any element or attribute name
        [TestCase("", "xmlns:a14='http://schemas.microsoft.com/office/drawing/2010/main'", "a14")]
        [TestCase("xmlns:a14='http://schemas.microsoft.com/office/drawing/2010/main'", "", "a14")]
        [TestCase("xmlns:a14='http://schemas.microsoft.com/office/drawing/2010/main'", "xmlns:sle15='http://schemas.microsoft.com/office/drawing/2012/slicer'", "a14 sle15")]
        public void TestAlternateContentKeepsRequiredNamespaces(string rootNamespaces, string alternateContentNamespaces, string requires)
        {
            XmlDocument xml = new XmlDocument();
            xml.LoadXml($@"<xdr:wsDr xmlns:xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing' xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' {rootNamespaces}>
<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
<mc:AlternateContent xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006' {alternateContentNamespaces}><mc:Choice Requires='{requires}'><xdr:graphicFrame macro=''><xdr:nvGraphicFramePr><xdr:cNvPr id='2' name='Region'/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x='0' y='0'/><a:ext cx='0' cy='0'/></xdr:xfrm><a:graphic><a:graphicData uri='http://schemas.microsoft.com/office/drawing/2010/slicer'><sle:slicer xmlns:sle='http://schemas.microsoft.com/office/drawing/2010/slicer' name='Region'/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback/></mc:AlternateContent>
<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>");
            XSSFWorkbook wb1 = new XSSFWorkbook();
            XSSFDrawing drawing = (XSSFDrawing)wb1.CreateSheet().CreateDrawingPatriarch();
            drawing.GetCTDrawing().Set(CT_Drawing.Parse(xml, POIXMLDocumentPart.NamespaceManager));

            XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb1);
            wb1.Close();
            XSSFDrawing drawing2 = (XSSFDrawing)wb2.GetSheetAt(0).DrawingPatriarch;
            XmlDocument saved = new XmlDocument();
            using(Stream stream = drawing2.GetPackagePart().GetInputStream())
            {
                saved.Load(stream);
            }
            wb2.Close();

            XmlElement choice = (XmlElement)saved.GetElementsByTagName("mc:Choice")[0];
            ClassicAssert.AreEqual(requires, choice.GetAttribute("Requires"));
            XmlElement source = (XmlElement)xml.GetElementsByTagName("mc:Choice")[0];
            foreach(string prefix in requires.Split(' '))
            {
                ClassicAssert.AreEqual(source.GetNamespaceOfPrefix(prefix), choice.GetNamespaceOfPrefix(prefix), prefix);
            }
        }

        private static void checkRewrite(XSSFWorkbook wb)
        {
            XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            ClassicAssert.IsNotNull(wb2);
            wb2.Close();
        }
    }
}


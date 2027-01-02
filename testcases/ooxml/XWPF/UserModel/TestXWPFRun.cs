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
using NUnit.Framework;
using System;
using NPOI.OpenXml4Net.OPC;
using NPOI.OpenXmlFormats.Wordprocessing;
using NPOI.Util;
using NPOI.WP.UserModel;
using NPOI.XDDF.UserModel.Chart;
using NPOI.XWPF.Model;
using NPOI.XWPF.UserModel;
using NUnit.Framework.Legacy;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using NPOI;

namespace TestCases.XWPF.UserModel
{
    using CT_Blip = NPOI.OpenXmlFormats.Dml.CT_Blip;
    using CT_BlipFillProperties = NPOI.OpenXmlFormats.Dml.CT_BlipFillProperties;
    using CT_Picture = NPOI.OpenXmlFormats.Dml.Picture.CT_Picture;

    /**
     * Tests for XWPF Run
     */
    [TestFixture]
    public class TestXWPFRun
    {
        public CT_R ctRun;
        public XWPFParagraph p;
        public IRunBody irb;
        XWPFDocument doc;
        [SetUp]
        public void SetUp()
        {
            doc = new XWPFDocument();
            p = doc.CreateParagraph();
            irb = p;
            this.ctRun = new CT_R();
        }

        [Test]
        public void TestSetGetText()
        {
            ctRun.AddNewT().Value = ("TEST STRING");
            ctRun.AddNewT().Value = ("TEST2 STRING");
            ctRun.AddNewT().Value = ("TEST3 STRING");

            ClassicAssert.AreEqual(3, ctRun.SizeOfTArray());
            XWPFRun run = new XWPFRun(ctRun, irb);

            ClassicAssert.AreEqual("TEST2 STRING", run.GetText(1));

            run.SetText("NEW STRING", 0);
            ClassicAssert.AreEqual("NEW STRING", run.GetText(0));

            //Run.Text=("xxx",14);
            //Assert.Fail("Position wrong");
        }

        [Test]
        public void TestSetGetBold()
        {
            CT_RPr rpr = ctRun.AddNewRPr();
            rpr.AddNewB().val = true;

            XWPFRun run = new XWPFRun(ctRun, irb);
            ClassicAssert.AreEqual(true, run.IsBold);

            run.IsBold = (false);
            // Implementation detail: POI natively prefers <w:b w:val="false"/>,
            // but should correctly read val="0" and val="off"
            ClassicAssert.AreEqual(false, run.IsBold);
            ClassicAssert.AreEqual(false, rpr.b.val);
        }

        [Test]
        public void TestSetGetItalic()
        {
            CT_RPr rpr = ctRun.AddNewRPr();
            rpr.AddNewI().val = true;

            XWPFRun run = new XWPFRun(ctRun, irb);
            ClassicAssert.AreEqual(true, run.IsItalic);

            run.IsItalic = false;
            ClassicAssert.AreEqual(false, rpr.i.val);
        }

        [Test]
        public void TestSetGetRtl()
        {
            XWPFRun run = new XWPFRun(ctRun, irb);
            // default: no rPr, IsRtl should be false
            ClassicAssert.AreEqual(false, run.IsRtl);

            CT_RPr rpr = ctRun.AddNewRPr();
            rpr.AddNewRtl().val = true;
            ClassicAssert.AreEqual(true, run.IsRtl);

            run.IsRtl = false;
            ClassicAssert.AreEqual(false, rpr.rtl.val);
        }

        [Test]
        public void TestSetGetStrike()
        {
            CT_RPr rpr = ctRun.AddNewRPr();
            rpr.AddNewStrike().val = true;

            XWPFRun run = new XWPFRun(ctRun, irb);
            ClassicAssert.IsTrue(run.IsStrikeThrough);

            run.IsStrikeThrough = false;
            ClassicAssert.AreEqual(false, rpr.strike.val);
        }

        [Test]
        public void TestSetGetUnderline()
        {
            CT_RPr rpr = ctRun.AddNewRPr();
            rpr.AddNewU().val = (ST_Underline.dash);

            XWPFRun run = new XWPFRun(ctRun, irb);
            ClassicAssert.AreEqual(UnderlinePatterns.Dash, run.Underline);

            run.Underline = UnderlinePatterns.None;
            ClassicAssert.AreEqual(ST_Underline.none, rpr.u.val);
        }


        [Test]
        public void TestSetGetFontFamily()
        {
            CT_RPr rpr = ctRun.AddNewRPr();
            rpr.AddNewRFonts().ascii = ("Times New Roman");

            XWPFRun run = new XWPFRun(ctRun, irb);
            ClassicAssert.AreEqual("Times New Roman", run.FontFamily);

            run.FontFamily = ("Verdana");
            ClassicAssert.AreEqual("Verdana", rpr.rFonts.ascii);
        }


        [Test]
        public void TestSetGetFontSize()
        {
            CT_RPr rpr = ctRun.AddNewRPr();
            rpr.AddNewSz().val = 14;

            XWPFRun run = new XWPFRun(ctRun, irb);
            ClassicAssert.AreEqual(7.0, run.FontSize);

            run.FontSize = 24;
            ClassicAssert.AreEqual(48, (int) rpr.sz.val);

            run.FontSize = 24.5;
            ClassicAssert.AreEqual(24.5, run.FontSize);
        }


        [Test]
        public void TestSetGetTextForegroundBackground()
        {
            CT_RPr rpr = ctRun.AddNewRPr();
            rpr.AddNewPosition().val = "4000";

            XWPFRun run = new XWPFRun(ctRun, irb);
            ClassicAssert.AreEqual(4000, run.TextPosition);

            run.TextPosition = (2400);
            ClassicAssert.AreEqual(2400, int.Parse(rpr.position.val));
        }
        [Test]
        public void TestSetGetColor()
        {
            XWPFRun run = new XWPFRun(ctRun, irb);
            run.SetColor("0F0F0F");
            String clr = run.GetColor();
            ClassicAssert.AreEqual("0F0F0F", clr);
        }
        [Test]
        public void TestAddCarriageReturn()
        {
            ctRun.AddNewT().Value = ("TEST STRING");
            ctRun.AddNewCr();
            ctRun.AddNewT().Value = ("TEST2 STRING");
            ctRun.AddNewCr();
            ctRun.AddNewT().Value = ("TEST3 STRING");
            ClassicAssert.AreEqual(2, ctRun.SizeOfCrArray());

            XWPFRun run = new XWPFRun(new CT_R(), irb);
            run.AppendText("T1");
            run.AddCarriageReturn();
            run.AddCarriageReturn();
            run.AppendText("T2");
            run.AddCarriageReturn();
            ClassicAssert.AreEqual(3, run.GetCTR().GetCrList().Count);
            ClassicAssert.AreEqual("T1\n\nT2\n", run.ToString());
        }

        [Test]
        public void TestAddTabsAndLineBreaks()
        {
            ctRun.AddNewT().Value = "TEST STRING";
            ctRun.AddNewCr();
            ctRun.AddNewT().Value = "TEST2 STRING";
            ctRun.AddNewTab();
            ctRun.AddNewT().Value = "TEST3 STRING";
            ClassicAssert.AreEqual(1, ctRun.SizeOfCrArray());
            ClassicAssert.AreEqual(1, ctRun.SizeOfTabArray());

            XWPFRun run = new XWPFRun(new CT_R(), irb);
            run.AppendText("T1");
            run.AddCarriageReturn();
            run.AppendText("T2");
            run.AddTab();
            run.AppendText("T3");
            ClassicAssert.AreEqual(1, run.GetCTR().GetCrList().Count);
            ClassicAssert.AreEqual(1, run.GetCTR().GetTabList().Count);

            ClassicAssert.AreEqual("T1\nT2\tT3", run.ToString());
        }


        [Test]
        public void TestAddPageBreak()
        {
            ctRun.AddNewT().Value = "TEST STRING";
            ctRun.AddNewBr();
            ctRun.AddNewT().Value = "TEST2 STRING";
            CT_Br breac = ctRun.AddNewBr();
            breac.clear = ST_BrClear.left;
            ctRun.AddNewT().Value = "TEST3 STRING";
            ClassicAssert.AreEqual(2, ctRun.SizeOfBrArray());

            XWPFRun run = new XWPFRun(new CT_R(), irb);
            run.SetText("TEXT1");
            run.AddBreak();
            run.SetText("TEXT2");
            run.AddBreak(BreakType.TEXTWRAPPING);
            ClassicAssert.AreEqual(2, run.GetCTR().SizeOfBrArray());
        }

        /**
         * Test that on an existing document, we do the
         *  right thing with it
         * @ 
         */
        [Test]
        public void TestExisting()
        {
            XWPFDocument doc = XWPFTestDataSamples.OpenSampleDocument("TestDocument.docx");
            XWPFParagraph p;
            XWPFRun run;


            // First paragraph is simple
            p = doc.GetParagraphArray(0);
            ClassicAssert.AreEqual("This is a test document.", p.Text);
            ClassicAssert.AreEqual(2, p.Runs.Count);

            run = p.Runs[0];
            ClassicAssert.AreEqual("This is a test document", run.ToString());
            ClassicAssert.AreEqual(false, run.IsBold);
            ClassicAssert.AreEqual(false, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);
            ClassicAssert.AreEqual(null, run.GetCTR().rPr);

            run = p.Runs[1];
            ClassicAssert.AreEqual(".", run.ToString());
            ClassicAssert.AreEqual(false, run.IsBold);
            ClassicAssert.AreEqual(false, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);
            ClassicAssert.AreEqual(null, run.GetCTR().rPr);


            // Next paragraph is all in one style, but a different one
            p = doc.GetParagraphArray(1);
            ClassicAssert.AreEqual("This bit is in bold and italic", p.Text);
            ClassicAssert.AreEqual(1, p.Runs.Count);

            run = p.Runs[0];
            ClassicAssert.AreEqual("This bit is in bold and italic", run.ToString());
            ClassicAssert.AreEqual(true, run.IsBold);
            ClassicAssert.AreEqual(true, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);
            ClassicAssert.AreEqual(true, run.GetCTR().rPr.IsSetB());
            ClassicAssert.AreEqual(false, run.GetCTR().rPr.b.IsSetVal());


            // Back to normal
            p = doc.GetParagraphArray(2);
            ClassicAssert.AreEqual("Back to normal", p.Text);
            ClassicAssert.AreEqual(1, p.Runs.Count);

            run = p.Runs[(0)];
            ClassicAssert.AreEqual("Back to normal", run.ToString());
            ClassicAssert.AreEqual(false, run.IsBold);
            ClassicAssert.AreEqual(false, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);
            ClassicAssert.AreEqual(null, run.GetCTR().rPr);


            // Different styles in one paragraph
            p = doc.GetParagraphArray(3);
            ClassicAssert.AreEqual("This contains BOLD, ITALIC and BOTH, as well as RED and YELLOW text.", p.Text);
            ClassicAssert.AreEqual(11, p.Runs.Count);

            run = p.Runs[(0)];
            ClassicAssert.AreEqual("This contains ", run.ToString());
            ClassicAssert.AreEqual(false, run.IsBold);
            ClassicAssert.AreEqual(false, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);
            ClassicAssert.AreEqual(null, run.GetCTR().rPr);

            run = p.Runs[(1)];
            ClassicAssert.AreEqual("BOLD", run.ToString());
            ClassicAssert.AreEqual(true, run.IsBold);
            ClassicAssert.AreEqual(false, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);

            run = p.Runs[2];
            ClassicAssert.AreEqual(", ", run.ToString());
            ClassicAssert.AreEqual(false, run.IsBold);
            ClassicAssert.AreEqual(false, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);
            ClassicAssert.AreEqual(null, run.GetCTR().rPr);

            run = p.Runs[(3)];
            ClassicAssert.AreEqual("ITALIC", run.ToString());
            ClassicAssert.AreEqual(false, run.IsBold);
            ClassicAssert.AreEqual(true, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);

            run = p.Runs[(4)];
            ClassicAssert.AreEqual(" and ", run.ToString());
            ClassicAssert.AreEqual(false, run.IsBold);
            ClassicAssert.AreEqual(false, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);
            ClassicAssert.AreEqual(null, run.GetCTR().rPr);

            run = p.Runs[(5)];
            ClassicAssert.AreEqual("BOTH", run.ToString());
            ClassicAssert.AreEqual(true, run.IsBold);
            ClassicAssert.AreEqual(true, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);

            run = p.Runs[(6)];
            ClassicAssert.AreEqual(", as well as ", run.ToString());
            ClassicAssert.AreEqual(false, run.IsBold);
            ClassicAssert.AreEqual(false, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);
            ClassicAssert.AreEqual(null, run.GetCTR().rPr);

            run = p.Runs[(7)];
            ClassicAssert.AreEqual("RED", run.ToString());
            ClassicAssert.AreEqual(false, run.IsBold);
            ClassicAssert.AreEqual(false, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);

            run = p.Runs[(8)];
            ClassicAssert.AreEqual(" and ", run.ToString());
            ClassicAssert.AreEqual(false, run.IsBold);
            ClassicAssert.AreEqual(false, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);
            ClassicAssert.AreEqual(null, run.GetCTR().rPr);

            run = p.Runs[(9)];
            ClassicAssert.AreEqual("YELLOW", run.ToString());
            ClassicAssert.AreEqual(false, run.IsBold);
            ClassicAssert.AreEqual(false, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);

            run = p.Runs[(10)];
            ClassicAssert.AreEqual(" text.", run.ToString());
            ClassicAssert.AreEqual(false, run.IsBold);
            ClassicAssert.AreEqual(false, run.IsItalic);
            ClassicAssert.IsFalse(run.IsStrikeThrough);
            ClassicAssert.AreEqual(null, run.GetCTR().rPr);
        }

        [Test]
        public void TestPictureInHeader()
        {
            XWPFDocument sampleDoc = XWPFTestDataSamples.OpenSampleDocument("headerPic.docx");
            XWPFHeaderFooterPolicy policy = sampleDoc.GetHeaderFooterPolicy();

            XWPFHeader header = policy.GetDefaultHeader();

            int count = 0;

            foreach(XWPFParagraph p in header.Paragraphs)
            {
                foreach(XWPFRun r in p.Runs)
                {
                    List<XWPFPicture> pictures = r.GetEmbeddedPictures();

                    foreach(XWPFPicture pic in pictures)
                    {
                        ClassicAssert.IsNotNull(pic.GetPictureData());
                        ClassicAssert.AreEqual("DOZOR", pic.GetDescription());
                    }

                    count += pictures.Count;
                }
            }

            ClassicAssert.AreEqual(1, count);
        }


        [Test]
        public void TestAddPicture()
        {
            XWPFDocument doc = XWPFTestDataSamples.OpenSampleDocument("TestDocument.docx");
            XWPFParagraph p = doc.GetParagraphArray(2);
            XWPFRun r = p.Runs[0];

            ClassicAssert.AreEqual(0, doc.AllPictures.Count);
            ClassicAssert.AreEqual(0, r.GetEmbeddedPictures().Count);

            r.AddPicture(new MemoryStream(new byte[0]), (int) PictureType.JPEG, "test.jpg", 21, 32);

            ClassicAssert.AreEqual(1, doc.AllPictures.Count);
            ClassicAssert.AreEqual(1, r.GetEmbeddedPictures().Count);
        }

        /**
         * Bugzilla #58237 - Unable to add image to word document header
         *
         * @throws Exception
         */
        [Test]
        public void TestAddPictureInHeader()
        {
            XWPFDocument doc = XWPFTestDataSamples.OpenSampleDocument("TestDocument.docx");
            XWPFHeader hdr = doc.CreateHeader(HeaderFooterType.DEFAULT);
            XWPFParagraph p = hdr.CreateParagraph();
            XWPFRun r = p.CreateRun();

            ClassicAssert.AreEqual(0, hdr.AllPictures.Count);
            ClassicAssert.AreEqual(0, r.GetEmbeddedPictures().Count);

            r.AddPicture(new ByteArrayInputStream(new byte[0]), (int) PictureType.JPEG, "test.jpg", 21, 32);

            ClassicAssert.AreEqual(1, hdr.AllPictures.Count);
            ClassicAssert.AreEqual(1, r.GetEmbeddedPictures().Count);

            XWPFPicture pic = r.GetEmbeddedPictures()[0];
            CT_Picture ctPic = pic.GetCTPicture();
            CT_BlipFillProperties ctBlipFill = ctPic.blipFill;

            ClassicAssert.IsNotNull(ctBlipFill);

            CT_Blip ctBlip = ctBlipFill.blip;

            ClassicAssert.IsNotNull(ctBlip);
            ClassicAssert.AreEqual("rId1", ctBlip.embed);

            XWPFDocument docBack = XWPFTestDataSamples.WriteOutAndReadBack(doc);
            XWPFHeader hdrBack = docBack.GetHeaderArray(0);
            XWPFParagraph pBack = hdrBack.GetParagraphArray(0);
            XWPFRun rBack = pBack.Runs[0];

            ClassicAssert.AreEqual(1, hdrBack.AllPictures.Count);
            ClassicAssert.AreEqual(1, rBack.GetEmbeddedPictures().Count);
        }

        /**
         * Bugzilla #52288 - setting the font family on the
         *  run mustn't NPE
         */
        [Test]
        public void TestSetFontFamily_52288()
        {
            XWPFDocument doc = XWPFTestDataSamples.OpenSampleDocument("52288.docx");
            IEnumerator<XWPFParagraph> paragraphs = doc.Paragraphs.GetEnumerator();
            while(paragraphs.MoveNext())
            {
                XWPFParagraph paragraph = paragraphs.Current;
                foreach(XWPFRun run in paragraph.Runs)
                {
                    if(run != null)
                    {
                        String text = run.GetText(0);
                        if(text != null)
                        {
                            run.FontFamily = ("Times New Roman");
                        }
                    }
                }
            }
        }

        [Test]
        public void TestBug55476()
        {
            byte[] image = XWPFTestDataSamples.GetImage("abstract1.jpg");
            using var document = new XWPFDocument();
            document.CreateParagraph().CreateRun().AddPicture(
                    new MemoryStream(image), (int) PictureType.JPEG, "test.jpg", Units.ToEMU(300), Units.ToEMU(100));
            using var docBack = XWPFTestDataSamples.WriteOutAndReadBack(document);
            List<XWPFPicture> pictures = docBack.GetParagraphArray(0).Runs[0].GetEmbeddedPictures();
            ClassicAssert.AreEqual(1, pictures.Count);
        }

        [Test]
        public void TestBug58922()
        {
            using XWPFDocument document = new XWPFDocument();
            XWPFRun run = document.CreateParagraph().CreateRun();
            ClassicAssert.AreEqual(-1, run.FontSize);
            run.FontSize = 10;
            ClassicAssert.AreEqual(10, run.FontSize);
            run.FontSize = short.MaxValue - 1;
            ClassicAssert.AreEqual(short.MaxValue - 1, run.FontSize);
            run.FontSize = short.MaxValue;
            ClassicAssert.AreEqual(short.MaxValue, run.FontSize);
            run.FontSize = short.MaxValue + 1;
            ClassicAssert.AreEqual(short.MaxValue + 1, run.FontSize);
            run.FontSize = int.MaxValue - 1;
            ClassicAssert.AreEqual(int.MaxValue - 1, run.FontSize);
            run.FontSize = int.MaxValue;
            ClassicAssert.AreEqual(int.MaxValue, run.FontSize);
            run.FontSize = -1;
            ClassicAssert.AreEqual(-1, run.FontSize);
            ClassicAssert.AreEqual(-1, run.TextPosition);
            run.TextPosition = 10;
            ClassicAssert.AreEqual(10, run.TextPosition);
            run.TextPosition = short.MaxValue - 1;
            ClassicAssert.AreEqual(short.MaxValue - 1, run.TextPosition);
            run.TextPosition = short.MaxValue;
            ClassicAssert.AreEqual(short.MaxValue, run.TextPosition);
            run.TextPosition = short.MaxValue + 1;
            ClassicAssert.AreEqual(short.MaxValue + 1, run.TextPosition);
            run.TextPosition = short.MaxValue + 1;
            ClassicAssert.AreEqual(short.MaxValue + 1, run.TextPosition);
            run.TextPosition = int.MaxValue - 1;
            ClassicAssert.AreEqual(int.MaxValue - 1, run.TextPosition);
            run.TextPosition = int.MaxValue;
            ClassicAssert.AreEqual(int.MaxValue, run.TextPosition);
            run.TextPosition = -1;
            ClassicAssert.AreEqual(-1, run.TextPosition);
        }

        [Test]
        public void TestWhitespace()
        {
            String[]
            text = new String[] {
                "  The quick brown fox",
                "\t\tjumped over the lazy dog"
            };
            using MemoryStream bos = new MemoryStream();
            using XWPFDocument doc = new XWPFDocument();
            foreach(String s in text)
            {
                XWPFParagraph p1 = doc.CreateParagraph();
                XWPFRun r1 = p1.CreateRun();
                r1.SetText(s);
            }
            doc.Write(bos);

            using MemoryStream bis = new MemoryStream(bos.ToArray());
            var doc2 = new XWPFDocument(bis);

            var paragraphs = doc2.Paragraphs;
            ClassicAssert.AreEqual(2, paragraphs.Count);
            for(int i = 0; i < text.Length; i++)
            {
                XWPFParagraph p1 = paragraphs[i];
                String expected = text[i];
                ClassicAssert.AreEqual(expected, p1.Text);
                CT_P ctp = p1.GetCTP();
                CT_R ctr = ctp.GetRArray(0);
                CT_Text ctText = ctr.GetTArray(0);
                // if text has leading whitespace then expect xml-fragment to have xml:space="preserve" set
                // <xml-fragment xml:space="preserve" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                bool isWhitespace = Character.isWhitespace(expected[0]);
                ClassicAssert.AreEqual(isWhitespace, ctText.space == "preserve");
            }
        }
        [Test]
        public void TestGetNumberOfTexts()
        {
            using XWPFDocument doc = new XWPFDocument();
            var p = doc.CreateParagraph();
            XWPFRun run = p.CreateRun();
            ClassicAssert.AreEqual(0, run.NumberOfTexts);
            run.SetText("TEST STRING");
            ClassicAssert.AreEqual(1, run.NumberOfTexts);
        }
        [Test]
        public void TestSetStyleId()
        {
            using var document = XWPFTestDataSamples.OpenSampleDocument("SampleDoc.docx");

            XWPFRun run = document.CreateParagraph().CreateRun();

            String styleId = "bolditalic";
            run.SetStyle(styleId);
            String candStyleId = run.GetCTR().rPr.rStyle.val;
            ClassicAssert.IsNotNull(candStyleId, "Expected to find a run style ID");
            ClassicAssert.AreEqual(styleId, candStyleId);

            ClassicAssert.AreEqual(styleId, run.GetStyle());

            document.Close();
        }

        [Test]
        public void TestSetGetTextScale()
        {
            using(XWPFDocument document = new XWPFDocument())
            {
                XWPFRun run = document.CreateParagraph().CreateRun();
                ClassicAssert.AreEqual(100, run.TextScale);
                run.TextScale =200;
                ClassicAssert.AreEqual(200, run.TextScale);
            }
        }

        [Test]
        public void TestSetGetTextHighlightColor()
        {
            using(XWPFDocument document = new XWPFDocument())
            {
                XWPFRun run = document.CreateParagraph().CreateRun();
                ClassicAssert.AreEqual(ST_HighlightColor.none, run.TextHightlightColor);
                ClassicAssert.AreEqual(false, run.IsHighlighted);
                run.TextHighlightColor = ("darkGreen"); // See 17.18.40 ST_HighlightColor (Text Highlight Colors)
                ClassicAssert.AreEqual(ST_HighlightColor.darkGreen, run.TextHightlightColor);
                ClassicAssert.AreEqual(true, run.IsHighlighted);
                run.TextHighlightColor = ("none");
                ClassicAssert.AreEqual(false, run.IsHighlighted);
            }
        }

        [Test]
        public void TestSetGetVanish()
        {
            using(XWPFDocument document = new XWPFDocument())
            {
                XWPFRun run = document.CreateParagraph().CreateRun();
                ClassicAssert.AreEqual(false, run.IsVanish);
                run.IsVanish = (true);
                ClassicAssert.AreEqual(true, run.IsVanish);
                run.IsVanish = (false);
                ClassicAssert.AreEqual(false, run.IsVanish);
            }
        }

        [Test]
        public void TestSetVerticalAlignment()
        {
            using(XWPFDocument document = new XWPFDocument())
            {
                XWPFRun run = document.CreateParagraph().CreateRun();
                ClassicAssert.AreEqual(ST_VerticalAlignRun.baseline, run.VerticalAlignment);
                run.VerticalAlignment = ST_VerticalAlignRun.subscript;
                ClassicAssert.AreEqual(ST_VerticalAlignRun.subscript, run.VerticalAlignment);
                run.VerticalAlignment = ST_VerticalAlignRun.superscript;
                ClassicAssert.AreEqual(ST_VerticalAlignRun.superscript, run.VerticalAlignment);
            }
        }

        [Test]
        public void TestSetGetVAlign()
        {
            var rpr = ctRun.AddNewRPr();
            rpr.AddNewVertAlign().val = ST_VerticalAlignRun.subscript;

            XWPFRun run = new XWPFRun(ctRun, p);
            ClassicAssert.AreEqual(VerticalAlign.SUBSCRIPT, run.Subscript);

            run.Subscript =VerticalAlign.BASELINE;
            ClassicAssert.AreEqual(ST_VerticalAlignRun.baseline, rpr.vertAlign.val);
        }


        [Test]
        public void TestSetGetEmphasisMark()
        {
            using(XWPFDocument document = new XWPFDocument())
            {
                XWPFRun run = document.CreateParagraph().CreateRun();
                ClassicAssert.AreEqual(ST_Em.none, run.EmphasisMark);
                run.EmphasisMark = ST_Em.dot;
                ClassicAssert.AreEqual(ST_Em.dot, run.EmphasisMark);
            }
        }

        [Test]
        public void TestSetGetUnderlineColor()
        {
            using XWPFDocument document = new XWPFDocument();
            XWPFRun run = document.CreateParagraph().CreateRun();
            ClassicAssert.AreEqual("auto", run.UnderlineColor);
            String colorRgb = "C0F1a2";
            run.UnderlineColor = (colorRgb);
            ClassicAssert.AreEqual(colorRgb.ToLower(), run.UnderlineColor);
            run.UnderlineColor = ("auto");
            ClassicAssert.AreEqual("auto", run.UnderlineColor);
        }

        [Test]
        public void TestSetGetUnderlineThemeColor()
        {
            using XWPFDocument document = new XWPFDocument();
            XWPFRun run = document.CreateParagraph().CreateRun();
            ClassicAssert.AreEqual("none", run.UnderlineThemeColor);
            String colorName = "accent4";
            run.UnderlineThemeColor = (colorName);
            ClassicAssert.AreEqual(colorName, run.UnderlineThemeColor);
            run.UnderlineThemeColor =("none");
            ClassicAssert.AreEqual("none", run.UnderlineThemeColor);
        }
        [Test]
        public void TestGetEmbeddedCharts()
        {
            using(XWPFDocument sampleDoc = XWPFTestDataSamples.OpenSampleDocument("61745.docx"))
            {
                List<XWPFChart> charts = sampleDoc.GetCharts();
                ClassicAssert.AreEqual(2, charts.Count);
                List<XWPFChart> run1Charts = sampleDoc.GetParagraphArray(0).Runs[0].GetEmbeddedCharts();
                ClassicAssert.AreEqual(1, run1Charts.Count);
                ClassicAssert.AreEqual(charts[0], run1Charts[0]);
                List<XWPFChart> run2Charts = sampleDoc.GetParagraphArray(1).Runs[0].GetEmbeddedCharts();
                ClassicAssert.AreEqual(1, run2Charts.Count);
                ClassicAssert.AreEqual(charts[1], run2Charts[0]);
            }
        }
        [Test]
        public void TestAddChartGetEmbeddedCharts() {
            XWPFRun run1 = p.CreateRun();
            XWPFChart chart1 = doc.CreateChart(run1, XDDFChart.DEFAULT_WIDTH, XDDFChart.DEFAULT_HEIGHT);
            ClassicAssert.AreEqual(1, run1.GetEmbeddedCharts().Count);
            ClassicAssert.AreEqual(chart1, run1.GetEmbeddedCharts()[0]);

            XWPFRun run2 = p.CreateRun();
            XWPFChart chart2 = doc.CreateChart(run2, XDDFChart.DEFAULT_WIDTH, XDDFChart.DEFAULT_HEIGHT);
            ClassicAssert.AreEqual(1, run2.GetEmbeddedCharts().Count);
            ClassicAssert.AreEqual(chart2, run2.GetEmbeddedCharts()[0]);

            XWPFRun run3 = p.CreateRun();
            ClassicAssert.AreEqual(0, run3.GetEmbeddedCharts().Count);
        }

        [Test]
        public void TestTextSkipsDeletedFieldCodesAndKeepsNoBreakHyphen()
        {
            CT_R ctRun = new CT_R();
            ctRun.AddNewT().Value = "TEST STRING 1";
            ctRun.AddNewInstrText().Value = "InstrText";
            ctRun.AddNewNoBreakHyphen();
            ctRun.AddNewDelInstrText().Value = "DelInstrText";
            ctRun.AddNewT().Value = "1";

            XWPFRun run = new XWPFRun(ctRun, p);

            ClassicAssert.AreEqual("TEST STRING 1\u20111", run.Text);
        }

        // a14 is not among the namespaces that NPOI always declares on w:document
        [TestCase("xmlns:a14='http://schemas.microsoft.com/office/drawing/2010/main'", "")]
        [TestCase("", "xmlns:a14='http://schemas.microsoft.com/office/drawing/2010/main'")]
        public void TestAlternateContentKeepsRequiredNamespaces(string rootNamespaces, string alternateContentNamespaces)
        {
            XmlElement alternateContent = RoundTripAlternateContent(rootNamespaces, alternateContentNamespaces,
                "<mc:Choice Requires='a14'><w:t>new</w:t></mc:Choice><mc:Fallback><w:t>old</w:t></mc:Fallback>");

            XmlElement choice = (XmlElement) alternateContent.FirstChild;
            ClassicAssert.AreEqual("mc:Choice", choice.Name);
            ClassicAssert.AreEqual("a14", choice.GetAttribute("Requires"));
            ClassicAssert.AreEqual("http://schemas.microsoft.com/office/drawing/2010/main", choice.GetNamespaceOfPrefix("a14"));
        }

        [Test]
        public void TestAlternateContentIgnoresUnrelatedChoice()
        {
            XmlElement alternateContent = RoundTripAlternateContent("xmlns:a14='http://schemas.microsoft.com/office/drawing/2010/main' xmlns:other='urn:other'", "",
                "<mc:Choice Requires='a14'><x:Choice xmlns:x='urn:x' Requires='other'/></mc:Choice>");

            ClassicAssert.IsTrue(alternateContent.HasAttribute("xmlns:a14"));
            ClassicAssert.IsFalse(alternateContent.HasAttribute("xmlns:other"));
        }

        private static XmlElement RoundTripAlternateContent(string rootNamespaces, string alternateContentNamespaces, string content)
        {
            MemoryStream empty = new MemoryStream();
            using(XWPFDocument doc = new XWPFDocument())
            {
                doc.Write(empty);
            }
            OPCPackage pkg = OPCPackage.Open(new MemoryStream(empty.ToArray()));
            using(StreamWriter writer = new StreamWriter(pkg.GetPart(PackagingUriHelper.CreatePartName("/word/document.xml")).GetOutputStream()))
            {
                writer.Write($"<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006' {rootNamespaces}>" +
                    $"<w:body><w:p><w:r><mc:AlternateContent {alternateContentNamespaces}>{content}</mc:AlternateContent></w:r></w:p></w:body></w:document>");
            }

            using XWPFDocument doc1 = new XWPFDocument(pkg);
            using XWPFDocument doc2 = XWPFTestDataSamples.WriteOutAndReadBack(doc1);
            XmlDocument saved = new XmlDocument();
            using(Stream stream = doc2.GetPackagePart().GetInputStream())
            {
                saved.Load(stream);
            }
            return (XmlElement) saved.GetElementsByTagName("mc:AlternateContent")[0];
        }

        [Test]
        public void TestExplicitOnOffValuesSurviveRoundTrip()
        {
            XmlDocument xml = new XmlDocument();
            xml.LoadXml("<w:rPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
                + "<w:b w:val=\"false\"/><w:i w:val=\"0\"/><w:caps/></w:rPr>");
            XWPFRun run = p.CreateRun();
            run.SetText("text");
            run.GetCTR().rPr = CT_RPr.Parse(xml.DocumentElement, POIXMLDocumentPart.NamespaceManager);
            AssertOnlyCapsIsOn(run);

            using XWPFDocument reopened = XWPFTestDataSamples.WriteOutAndReadBack(doc);
            AssertOnlyCapsIsOn(reopened.Paragraphs[0].Runs[0]);
        }

        private static void AssertOnlyCapsIsOn(XWPFRun run)
        {
            CT_RPr properties = run.GetCTR().rPr;
            ClassicAssert.IsTrue(properties.IsSetB());
            ClassicAssert.IsTrue(properties.IsSetI());
            ClassicAssert.IsFalse(run.IsBold);
            ClassicAssert.IsFalse(run.IsItalic);
            ClassicAssert.IsTrue(run.IsCapitalized);
        }

        [TestCase(ST_FFTextType.regular)]
        [TestCase(ST_FFTextType.number)]
        [TestCase(ST_FFTextType.currentDate)]
        public void TestTypeOfTextFormFieldIsSaved(ST_FFTextType type)
        {
            CT_FFTextInput input = new CT_FFTextInput();
            input.type.val = type;
            input.@default.val = "5";
            CT_FldChar begin = p.CreateRun().GetCTR().AddNewFldChar();
            begin.fldCharType = ST_FldCharType.begin;
            begin.ffData = new CT_FFData
            {
                Items = new object[] { input },
                ItemsElementName = new FFDataItemsType[] { FFDataItemsType.textInput }
            };

            using XWPFDocument reopened = XWPFTestDataSamples.WriteOutAndReadBack(doc);
            CT_FldChar saved = (CT_FldChar) reopened.Paragraphs[0].Runs[0].GetCTR().Items[0];
            CT_FFTextInput savedInput = (CT_FFTextInput) saved.ffData.Items[0];
            ClassicAssert.AreEqual(type, savedInput.type.val);
            ClassicAssert.AreEqual("5", savedInput.@default.val);
        }

        // typeField can be null, for example after input.type = null.
        [Test]
        public void TestTextFormFieldWithoutTypeIsSaved()
        {
            CT_FldChar begin = p.CreateRun().GetCTR().AddNewFldChar();
            begin.fldCharType = ST_FldCharType.begin;
            begin.ffData = new CT_FFData
            {
                Items = new object[] { new CT_FFTextInput { type = null } },
                ItemsElementName = new FFDataItemsType[] { FFDataItemsType.textInput }
            };

            using XWPFDocument reopened = XWPFTestDataSamples.WriteOutAndReadBack(doc);
            CT_FldChar saved = (CT_FldChar) reopened.Paragraphs[0].Runs[0].GetCTR().Items[0];
            ClassicAssert.AreEqual(ST_FFTextType.regular, ((CT_FFTextInput) saved.ffData.Items[0]).type.val);
        }

        [Test]
        public void TestReplaceTextKeepsStoredCaseOfCapsRun()
        {
            XWPFRun run = p.CreateRun();
            run.SetText("Hello old World");
            run.IsCapitalized = true;

            ClassicAssert.AreEqual("HELLO OLD WORLD", run.ToString());
            ClassicAssert.AreEqual("Hello old World", run.Text);

            run.ReplaceText("old", "new");
            ClassicAssert.AreEqual("Hello new World", run.GetText(0));

            doc.FindAndReplaceText("new", "Big");
            ClassicAssert.AreEqual("Hello Big World", run.GetText(0));
        }

        [TestCase("Hello", "World", "World\u2011x", 1)]
        [TestCase("x", "There", "Hello\u2011There", 1)]
        [TestCase("\u2011", "\u2011\u2011", "Hello\u2011\u2011x", 0)]
        [TestCase("o\u2011x", "0", "Hell0", 0)]
        [TestCase("Hello\u2011x", "A\u2011B", "A\u2011B", 1)]
        public void TestReplaceTextDoesNotDuplicateNoBreakHyphen(string oldText, string newText, string expected, int elements)
        {
            XWPFRun run = p.CreateRun();
            run.SetText("Hello");
            run.GetCTR().AddNewNoBreakHyphen();
            run.GetCTR().AddNewT().Value = "x";

            run.ReplaceText(oldText, newText);

            ClassicAssert.AreEqual(expected, run.Text);
            ClassicAssert.AreEqual(elements, run.GetCTR().SizeOfNoBreakHyphenArray());
            XWPFDocument reopened = XWPFTestDataSamples.WriteOutAndReadBack(doc);
            ClassicAssert.AreEqual(expected, reopened.Paragraphs[0].Runs[0].Text);
        }

        [Test]
        public void TestParagraphReplaceTextAcrossRunsKeepsNoBreakHyphen()
        {
            XWPFRun first = p.CreateRun();
            first.GetCTR().AddNewT().Value = "ab";
            first.GetCTR().AddNewNoBreakHyphen();
            first.GetCTR().AddNewT().Value = "Hel";
            XWPFRun second = p.CreateRun();
            second.SetText("lo");
            second.GetCTR().AddNewNoBreakHyphen();

            p.ReplaceText("Hello", "World");

            ClassicAssert.AreEqual("ab\u2011World", first.Text);
            ClassicAssert.AreEqual("\u2011", second.Text);
            ClassicAssert.AreEqual(1, first.GetCTR().SizeOfNoBreakHyphenArray());
        }

        [Test]
        public void TestFindAndReplaceTextDoesNotDuplicateNoBreakHyphen()
        {
            XWPFRun first = p.CreateRun();
            first.SetText("Hello");
            first.GetCTR().AddNewNoBreakHyphen();
            first.GetCTR().AddNewT().Value = "Wor";
            XWPFRun second = p.CreateRun();
            second.SetText("ld");
            second.GetCTR().AddNewNoBreakHyphen();
            second.GetCTR().AddNewT().Value = "end";

            doc.FindAndReplaceText("World", "There");

            ClassicAssert.AreEqual("Hello\u2011There", first.Text);
            ClassicAssert.AreEqual("\u2011end", second.Text);
            ClassicAssert.AreEqual(1, first.GetCTR().SizeOfNoBreakHyphenArray());
            ClassicAssert.AreEqual(1, second.GetCTR().SizeOfNoBreakHyphenArray());
        }

        [Test]
        public void TestParagraphReplaceTextIgnoresFieldInstructions()
        {
            XWPFRun first = p.CreateRun();
            first.GetCTR().AddNewDelInstrText().Value = "Hel";
            first.GetCTR().AddNewT().Value = "lo";
            p.CreateRun().SetText("!");

            p.ReplaceText("Hello!", "X");

            ClassicAssert.AreEqual("lo!", p.Text);
        }

        [Test]
        public void TestReplaceTextBesideNoBreakHyphenKeepsTabs()
        {
            XWPFRun run = p.CreateRun();
            run.SetText("A");
            run.GetCTR().AddNewTab();
            run.GetCTR().AddNewT().Value = "B";
            run.GetCTR().AddNewNoBreakHyphen();

            run.ReplaceText("B", "C");

            ClassicAssert.AreEqual("A\tC\u2011", run.Text);
            XWPFDocument reopened = XWPFTestDataSamples.WriteOutAndReadBack(doc);
            ClassicAssert.AreEqual("A\tC\u2011", reopened.Paragraphs[0].Runs[0].Text);
        }

        [Test]
        public void TestParagraphReplaceTextMatchesNoBreakHyphen()
        {
            XWPFRun run = p.CreateRun();
            run.SetText("a");
            run.GetCTR().AddNewNoBreakHyphen();
            run.GetCTR().AddNewT().Value = "b";

            foreach(string searched in new[] { "a\u2011b", "a\u2011", "\u2011b", "\u2011", "b" })
                ClassicAssert.AreEqual(searched, p.GetText(p.SearchText(searched, new PositionInParagraph())));

            p.ReplaceText("a\u2011b", "x");

            ClassicAssert.AreEqual("x", p.Text);
        }

        [TestCase(false)]
        [TestCase(true)]
        public void TestReplaceTextLeavesEmptyElementsInPlace(bool findAndReplace)
        {
            XWPFRun run = p.CreateRun();
            run.SetText("Hello");
            run.GetCTR().AddNewLastRenderedPageBreak();
            run.GetCTR().AddNewT().Value = " World";
            run.GetCTR().AddNewNoBreakHyphen();

            if(findAndReplace)
                doc.FindAndReplaceText("Hello World", "X");
            else
                run.ReplaceText("Hello World", "X");

            ClassicAssert.AreEqual("X\u2011", run.Text);
            XWPFDocument reopened = XWPFTestDataSamples.WriteOutAndReadBack(doc);
            ClassicAssert.AreEqual("X\u2011", reopened.Paragraphs[0].Runs[0].Text);
        }

        [Test]
        public void TestParagraphReplaceTextAroundDeletedFieldCode()
        {
            XWPFRun run = p.CreateRun();
            run.SetText("a");
            run.GetCTR().AddNewDelInstrText().Value = "Q";
            run.GetCTR().AddNewT().Value = "b";

            p.ReplaceText("ab", "Z");

            ClassicAssert.AreEqual("Z", p.Text);
        }

        [Test]
        public void TestReplaceTextAroundSoftHyphenKeepsTabs()
        {
            XWPFRun run = p.CreateRun();
            run.SetText("a");
            run.GetCTR().AddNewSoftHyphen();
            run.GetCTR().AddNewT().Value = "b";
            run.GetCTR().AddNewTab();
            run.GetCTR().AddNewT().Value = "c";

            run.ReplaceText("ab", "Z");

            ClassicAssert.AreEqual("Z\tc", run.Text);
        }

        [TestCase(false, false)]
        [TestCase(false, true)]
        [TestCase(true, false)]
        [TestCase(true, true)]
        public void TestReplaceTextWritesToTextRatherThanDeletedText(bool separateRuns, bool findAndReplace)
        {
            XWPFRun first = p.CreateRun();
            first.GetCTR().AddNewDelText().Value = "Hel";
            XWPFRun second = separateRuns ? p.CreateRun() : first;
            second.GetCTR().AddNewT().Value = "lo";

            if(findAndReplace)
                doc.FindAndReplaceText("Hello", "X");
            else
                p.ReplaceText("Hello", "X");

            // XWPFParagraph.Text leaves out runs that have deleted text
            ClassicAssert.AreEqual("X", string.Concat(System.Linq.Enumerable.Select(p.Runs, r => r.Text)));
            CT_R ctr = p.Runs[p.Runs.Count - 1].GetCTR();
            ClassicAssert.AreEqual("X", ctr.GetTArray(0).Value);
        }

        [Test]
        public void TestSearchTextContinuesFromNoBreakHyphen()
        {
            XWPFRun run = p.CreateRun();
            run.SetText("a");
            run.GetCTR().AddNewNoBreakHyphen();
            run.GetCTR().AddNewT().Value = "b";

            TextSegment segment = p.SearchText("\u2011b", new PositionInParagraph());

            ClassicAssert.IsNotNull(p.SearchText("b", segment.BeginPos));
        }

        [TestCase("a", 1, "b")]
        [TestCase("a", 2, "b")]
        [TestCase("", 1, "a")]
        [TestCase("", 2, "a")]
        [TestCase("a", 2, "")]
        public void TestSearchTextFindsEveryNoBreakHyphenOnce(string before, int hyphens, string after)
        {
            XWPFRun run = p.CreateRun();
            if(before.Length > 0)
                run.SetText(before);
            for(int i = 0; i < hyphens; i++)
                run.GetCTR().AddNewNoBreakHyphen();
            if(after.Length > 0)
                run.GetCTR().AddNewT().Value = after;

            int found = 0;
            var position = new PositionInParagraph();
            TextSegment segment;
            while(found < 10 && (segment = p.SearchText("\u2011", position)) != null)
            {
                found++;
                ClassicAssert.AreEqual("\u2011", p.GetText(segment));
                position = new PositionInParagraph(segment.EndRun, segment.EndText, segment.EndChar + 1);
            }

            ClassicAssert.AreEqual(hyphens, found);
        }

        [Test]
        public void TestSearchTextStartCharDoesNotSkipLaterText()
        {
            XWPFRun run = p.CreateRun();
            run.SetText("Xfoo");
            run.GetCTR().AddNewNoBreakHyphen();
            run.GetCTR().AddNewT().Value = "Ybar";

            ClassicAssert.IsNull(p.SearchText("foobar", new PositionInParagraph(0, 0, 1)));
        }
    }
}

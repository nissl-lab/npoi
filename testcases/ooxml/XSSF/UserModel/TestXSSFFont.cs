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

using NPOI;
using NPOI.HSSF.UserModel;
using NPOI.OOXML.XSSF.UserModel;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.Util;
using NPOI.XSSF;
using NPOI.XSSF.UserModel;
using NUnit.Framework;
using NUnit.Framework.Legacy;
using SkiaSharp;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using TestCases.SS.UserModel;

namespace TestCases.XSSF.UserModel
{
    [TestFixture]
    public class TestXSSFFont : BaseTestFont
    {

        public TestXSSFFont()
            : base(XSSFITestDataProvider.instance)
        {

        }
        [Test]
        public void TestDefaultFont()
        {
            BaseTestDefaultFont(null, 220, IndexedColors.Black.Index);
        }
        [Test]
        public void TestConstructor()
        {
            XSSFFont xssfFont = new XSSFFont();
            ClassicAssert.IsNotNull(xssfFont.GetCTFont());
        }
        [Test]
        public void TestBold()
        {
            CT_Font ctFont = new CT_Font();
            CT_BooleanProperty bool1 = ctFont.AddNewB();
            bool1.val = (false);
            ctFont.SetBArray(0, bool1);
            XSSFFont xssfFont = new XSSFFont(ctFont);
            ClassicAssert.AreEqual(false, xssfFont.IsBold);

            xssfFont.IsBold = (true);
            ClassicAssert.AreEqual(ctFont.b.Count, 1);
            ClassicAssert.AreEqual(true, ctFont.GetBArray(0).val);
        }
        [Test]
        public void TestCharSet()
        {
            CT_Font ctFont = new CT_Font();
            CT_IntProperty prop = ctFont.AddNewCharset();
            prop.val = (FontCharset.ANSI.Value);

            ctFont.SetCharsetArray(0, prop);
            XSSFFont xssfFont = new XSSFFont(ctFont);
            ClassicAssert.AreEqual(FontCharset.ANSI.Value, xssfFont.Charset);

            xssfFont.SetCharSet(FontCharset.DEFAULT);
            ClassicAssert.AreEqual(FontCharset.DEFAULT.Value, ctFont.GetCharsetArray(0).val);

            // Try with a few less usual ones:
            // Set with the Charset itself
            xssfFont.SetCharSet(FontCharset.RUSSIAN);
            ClassicAssert.AreEqual(FontCharset.RUSSIAN.Value, xssfFont.Charset);
            // And Set with the Charset index
            xssfFont.SetCharSet(FontCharset.ARABIC.Value);
            ClassicAssert.AreEqual(FontCharset.ARABIC.Value, xssfFont.Charset);
            xssfFont.SetCharSet((byte)(FontCharset.ARABIC.Value));
            ClassicAssert.AreEqual(FontCharset.ARABIC.Value, xssfFont.Charset);

            // This one isn't allowed
            ClassicAssert.AreEqual(null, FontCharset.ValueOf(9999));
            try
            {
                xssfFont.SetCharSet(9999);
                Assert.Fail("Shouldn't be able to Set an invalid charset");
            }
            catch (POIXMLException) { }


            // Now try with a few sample files

            // Normal charset
            XSSFWorkbook workbook = XSSFTestDataSamples.OpenSampleWorkbook("Formatting.xlsx");
            ClassicAssert.AreEqual(0,
                  ((XSSFCellStyle)workbook.GetSheetAt(0).GetRow(0).GetCell(0).CellStyle).GetFont().Charset
            );

            // GB2312 charact Set
            workbook = XSSFTestDataSamples.OpenSampleWorkbook("49273.xlsx");
            ClassicAssert.AreEqual(134,
                  ((XSSFCellStyle)workbook.GetSheetAt(0).GetRow(0).GetCell(0).CellStyle).GetFont().Charset
            );
        }
        [Test]
        public void TestFontName()
        {
            CT_Font ctFont = new CT_Font();
            CT_FontName fname = ctFont.AddNewName();
            fname.val = "Arial";
            ctFont.name = fname;

            XSSFFont xssfFont = new XSSFFont(ctFont);
            ClassicAssert.AreEqual("Arial", xssfFont.FontName);

            xssfFont.FontName = "Courier";
            ClassicAssert.AreEqual("Courier", ctFont.name.val);
        }
        [Test]
        public void TestFontNamesInSavedWorkbook()
        {
            using var workbook = new XSSFWorkbook();
            workbook.CreateSheet();

            var unnamed = workbook.CreateFont();
            var cleared = workbook.CreateFont();
            cleared.FontName = "Calibri";
            cleared.FontName = null;
            var named = workbook.CreateFont();
            named.FontName = "Courier";

            using var output = new MemoryStream();
            workbook.Write(output, true);
            output.Position = 0;

            using var reloaded = new XSSFWorkbook(output);
            using var styles = reloaded.GetStylesSource().GetPackagePart().GetInputStream();
            var root = XDocument.Load(styles).Root;
            var ns = root.Name.Namespace;
            var fonts = root.Element(ns + "fonts").Elements(ns + "font").ToArray();

            ClassicAssert.IsNull(fonts[0].Element(ns + "name"));
            ClassicAssert.IsNull(fonts[unnamed.Index].Element(ns + "name"));
            ClassicAssert.IsNull(fonts[cleared.Index].Element(ns + "name"));
            ClassicAssert.AreEqual("Courier", (string)fonts[named.Index].Element(ns + "name").Attribute("val"));
        }

        [Test]
        public void TestCloneUnnamedFontToHSSF()
        {
            using var xlsx = new XSSFWorkbook();
            using var xls = new HSSFWorkbook();
            var font = xls.CreateFont();
            font.CloneStyleFrom(xlsx.CreateFont());

            using var output = new MemoryStream();
            xls.Write(output, true);
            output.Position = 0;

            using var reloaded = new HSSFWorkbook(output);
            ClassicAssert.AreEqual(HSSFFont.FONT_ARIAL, reloaded.GetFontAt(font.Index).FontName);
        }

        [Test]
        public void TestItalic()
        {
            CT_Font ctFont = new CT_Font();
            CT_BooleanProperty bool1 = ctFont.AddNewI();
            bool1.val = (false);
            ctFont.SetIArray(0, bool1);

            XSSFFont xssfFont = new XSSFFont(ctFont);
            ClassicAssert.AreEqual(false, xssfFont.IsItalic);

            xssfFont.IsItalic = (true);
            ClassicAssert.AreEqual(1, ctFont.i.Count);
            ClassicAssert.AreEqual(true, ctFont.GetIArray(0).val);
            ClassicAssert.AreEqual(true, ctFont.GetIArray(0).val);
        }
        [Test]
        public void TestStrikeout()
        {
            CT_Font ctFont = new CT_Font();
            CT_BooleanProperty bool1 = ctFont.AddNewStrike();
            bool1.val = (false);
            ctFont.SetStrikeArray(0, bool1);

            XSSFFont xssfFont = new XSSFFont(ctFont);
            ClassicAssert.AreEqual(false, xssfFont.IsStrikeout);

            xssfFont.IsStrikeout = (true);
            ClassicAssert.AreEqual(1, ctFont.strike.Count);
            ClassicAssert.AreEqual(true, ctFont.GetStrikeArray(0).val);
            ClassicAssert.AreEqual(true, ctFont.GetStrikeArray(0).val);
        }
        [Test]
        public void TestFontHeight()
        {
            CT_Font ctFont = new CT_Font();
            CT_FontSize size = ctFont.AddNewSz();
            size.val = (11);
            ctFont.SetSzArray(0, size);

            XSSFFont xssfFont = new XSSFFont(ctFont);
            ClassicAssert.AreEqual(11, xssfFont.FontHeightInPoints);

            //should use FontHeightInPoints here, not FontHeight.
            xssfFont.FontHeightInPoints = 20;
            ClassicAssert.AreEqual(20.0, ctFont.GetSzArray(0).val, 0.0);
        }
        [Test]
        public void TestFontHeightInPoint()
        {
            CT_Font ctFont = new CT_Font();
            CT_FontSize size = ctFont.AddNewSz();
            size.val = (14);
            ctFont.SetSzArray(0, size);

            XSSFFont xssfFont = new XSSFFont(ctFont);
            ClassicAssert.AreEqual(14, xssfFont.FontHeightInPoints);

            xssfFont.FontHeightInPoints = (short)20;
            ClassicAssert.AreEqual(20.0, ctFont.GetSzArray(0).val, 0.0);
        }
        [Test]
        public void TestUnderline()
        {
            CT_Font ctFont = new CT_Font();
            CT_UnderlineProperty underlinePropr = ctFont.AddNewU();
            underlinePropr.val = (ST_UnderlineValues.single);
            ctFont.SetUArray(0, underlinePropr);

            XSSFFont xssfFont = new XSSFFont(ctFont);
            ClassicAssert.AreEqual(FontUnderlineType.Single, xssfFont.Underline);

            xssfFont.SetUnderline(FontUnderlineType.Double);
            ClassicAssert.AreEqual(1, ctFont.u.Count);
            ClassicAssert.AreEqual(ST_UnderlineValues.@double, ctFont.GetUArray(0).val);

            xssfFont.SetUnderline(FontUnderlineType.DoubleAccounting);
            ClassicAssert.AreEqual(1, ctFont.u.Count);
            ClassicAssert.AreEqual(ST_UnderlineValues.doubleAccounting, ctFont.GetUArray(0).val);
        }
        [Test]
        public void TestColor()
        {
            CT_Font ctFont = new CT_Font();
            CT_Color color = ctFont.AddNewColor();
            color.indexed = (uint)(XSSFFont.DEFAULT_FONT_COLOR);
            ctFont.SetColorArray(0, color);

            XSSFFont xssfFont = new XSSFFont(ctFont);
            ClassicAssert.AreEqual(IndexedColors.Black.Index, xssfFont.Color);

            xssfFont.Color = IndexedColors.Red.Index;
            ClassicAssert.AreEqual((uint)IndexedColors.Red.Index, ctFont.GetColorArray(0).indexed);
        }
        [Test]
        public void TestRgbColor()
        {
            CT_Font ctFont = new CT_Font();
            CT_Color color = ctFont.AddNewColor();

            //Integer.toHexString(0xFFFFFF).getBytes() = [102, 102, 102, 102, 102, 102]
            color.SetRgb(Encoding.ASCII.GetBytes("ffffff"));
            ctFont.SetColorArray(0, color);

            XSSFFont xssfFont = new XSSFFont(ctFont);
            ClassicAssert.AreEqual(ctFont.GetColorArray(0).GetRgb()[0], xssfFont.GetXSSFColor().RGB[0]);
            ClassicAssert.AreEqual(ctFont.GetColorArray(0).GetRgb()[1], xssfFont.GetXSSFColor().RGB[1]);
            ClassicAssert.AreEqual(ctFont.GetColorArray(0).GetRgb()[2], xssfFont.GetXSSFColor().RGB[2]);
            ClassicAssert.AreEqual(ctFont.GetColorArray(0).GetRgb()[3], xssfFont.GetXSSFColor().RGB[3]);

            xssfFont.Color = ((short)23);

            byte[] bytes = Encoding.ASCII.GetBytes(HexDump.ToHex(0xF1F1F1));
            color.rgb = (bytes);

            XSSFColor newColor = XSSFColor.From(color, null);
            xssfFont.SetColor(newColor);
            ClassicAssert.AreEqual(ctFont.GetColorArray(0).GetRgb()[2], newColor.RGB[2]);

            CollectionAssert.AreEqual(bytes, xssfFont.GetXSSFColor().RGB);
            ClassicAssert.AreEqual(0, xssfFont.Color);
        }
        [Test]
        public void TestBug62272()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            XSSFFont font = wb.CreateFont() as XSSFFont;
            font.SetColor(new XSSFColor(new byte[] { 0x00, 0x11, 0x22, 0x33 }, null));
            CollectionAssert.AreEqual(new byte[] { 0x00, 0x11, 0x22, 0x33 }, font.GetXSSFColor().ARGB);

            wb.Close();
        }
        [Test]
        public void TestBug62272a()
        {
            XSSFWorkbook wb1 = new XSSFWorkbook();
            XSSFSheet sheet = wb1.CreateSheet("test") as XSSFSheet;
            ICell cell = sheet.CreateRow(0).CreateCell(0);
            cell.SetCellValue("x");
            XSSFFont font = wb1.CreateFont() as XSSFFont;
            font.SetColor(new XSSFColor(new byte[] { 0x7f, 0x33, 0xCC, 0x66 }, null));
            XSSFCellStyle style = wb1.CreateCellStyle() as XSSFCellStyle;
            style.SetFont(font);
            cell.CellStyle = style;

            XSSFWorkbook wb2 = XSSFTestDataSamples.WriteOutAndReadBack(wb1);
            wb1.Close();
            XSSFFont font2 = ((XSSFCellStyle)wb2.GetSheetAt(0).GetRow(0).GetCell(0).CellStyle).GetFont();
            CollectionAssert.AreEqual(new byte[] { 0x7f, 0x33, 0xCC, 0x66 }, font2.GetXSSFColor().ARGB);

            wb2.Close();
        }
        [Test]
        public void TestSetColorOverridesThemeColor()
        {
            XSSFWorkbook wb = XSSFTestDataSamples.OpenSampleWorkbook("Themes.xlsx");
            XSSFFont font = wb.CreateFont() as XSSFFont;
            font.SetThemeColor(4);
            font.SetColor(new XSSFColor(new byte[] { 0x7f, 0x33, 0xCC, 0x66 }, null));
            CollectionAssert.AreEqual(new byte[] { 0x7f, 0x33, 0xCC, 0x66 }, font.GetXSSFColor().ARGB);

            wb.Close();
        }
        [Test]
        public void TestSetColorFromSKColorKeepsAlpha()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            XSSFFont font = wb.CreateFont() as XSSFFont;
            font.SetColor(new XSSFColor(new SKColor(0x33, 0xCC, 0x66, 0x7f)));
            CollectionAssert.AreEqual(new byte[] { 0x7f, 0x33, 0xCC, 0x66 }, font.GetXSSFColor().ARGB);

            wb.Close();
        }
        [Test]
        public void TestThemeColor()
        {
            CT_Font ctFont = new CT_Font();
            CT_Color color = ctFont.AddNewColor();
            color.theme = (1);
            color.themeSpecified = true;
            ctFont.SetColorArray(0, color);

            XSSFFont xssfFont = new XSSFFont(ctFont);
            ClassicAssert.AreEqual((short)ctFont.GetColorArray(0).theme, xssfFont.GetThemeColor());

            xssfFont.SetThemeColor(IndexedColors.Red.Index);
            ClassicAssert.AreEqual((uint)IndexedColors.Red.Index, ctFont.GetColorArray(0).theme);
        }
        [Test]
        public void TestFamily()
        {
            CT_Font ctFont = new CT_Font();
            CT_IntProperty family = ctFont.AddNewFamily();
            family.val = (FontFamily.MODERN.Value);
            ctFont.SetFamilyArray(0, family);

            XSSFFont xssfFont = new XSSFFont(ctFont);
            ClassicAssert.AreEqual(FontFamily.MODERN.Value, xssfFont.Family);
        }
        [Test]
        public void TestScheme()
        {
            CT_Font ctFont = new CT_Font();
            CT_FontScheme scheme = ctFont.AddNewScheme();
            scheme.val = (ST_FontScheme.major);
            ctFont.SetSchemeArray(0, scheme);

            XSSFFont font = new XSSFFont(ctFont);
            ClassicAssert.AreEqual(FontScheme.MAJOR, font.GetScheme());

            font.SetScheme(FontScheme.NONE);
            ClassicAssert.AreEqual(ST_FontScheme.none, ctFont.GetSchemeArray(0).val);
        }
        [Test]
        public void TestTypeOffset()
        {
            CT_Font ctFont = new CT_Font();
            CT_VerticalAlignFontProperty valign = ctFont.AddNewVertAlign();
            valign.val = (ST_VerticalAlignRun.baseline);
            ctFont.SetVertAlignArray(0, valign);

            XSSFFont font = new XSSFFont(ctFont);
            ClassicAssert.AreEqual(FontSuperScript.None, font.TypeOffset);

            font.TypeOffset = FontSuperScript.Super;
            ClassicAssert.AreEqual(ST_VerticalAlignRun.superscript, ctFont.GetVertAlignArray(0).val);
        }

        // store test from TestSheetUtil here as it uses XSSF
        [Test]
        public void TestCanComputeWidthXSSF()
        {
            IWorkbook wb = new XSSFWorkbook();

            // cannot check on result because on some machines we get back false here!
            SheetUtil.CanComputeColumnWidth(wb.GetFontAt((short)0));

            wb.Close();
        }

        // store test from TestSheetUtil here as it uses XSSF
        [Test]
        public void TestCanComputeWidthInvalidFont()
        {
            IFont font = new XSSFFont(new CT_Font());
            font.FontName = ("some non existing font name");

            // Even with invalid fonts we still get back useful data most of the time... 
            SheetUtil.CanComputeColumnWidth(font);
        }

        /// <summary>
        /// Test that fonts Get added properly
        /// </summary>
        [Test]
        public void TestFindFont()
        {
            XSSFWorkbook wb = new XSSFWorkbook();
            ClassicAssert.AreEqual(1, wb.NumberOfFonts);

            XSSFSheet s = wb.CreateSheet() as XSSFSheet;
            s.CreateRow(0);
            s.CreateRow(1);
            s.GetRow(0).CreateCell(0);
            s.GetRow(1).CreateCell(0);

            ClassicAssert.AreEqual(1, wb.NumberOfFonts);

            XSSFFont f1 = wb.GetFontAt(0) as XSSFFont;
            ClassicAssert.IsFalse(f1.IsBold);

            // Check that asking for the same font
            //  multiple times gives you the same thing.
            // Otherwise, our tests wouldn't work!
            ClassicAssert.AreSame(wb.GetFontAt(0), wb.GetFontAt(0));
            ClassicAssert.AreEqual(
                    wb.GetFontAt(0),
                    wb.GetFontAt(0)
            );

            // Look for a new font we have
            //  yet to add
            ClassicAssert.IsNull(
                    wb.FindFont(
                            false, IndexedColors.Indigo.Index, (short) 22,
                            "Thingy", false, true, (FontSuperScript) 2, (FontUnderlineType) 2
                    )
            );
            ClassicAssert.IsNull(
                    wb.GetStylesSource().FindFont(
                            false, new XSSFColor(IndexedColors.Indigo, new DefaultIndexedColorMap()), (short) 22,
                            "Thingy", false, true, (FontSuperScript) 2, (FontUnderlineType) 2
                    )
            );

            XSSFFont nf = wb.CreateFont() as XSSFFont;
            ClassicAssert.AreEqual(2, wb.NumberOfFonts);

            ClassicAssert.AreEqual(1, nf.IndexAsInt);
            ClassicAssert.AreEqual(nf, wb.GetFontAt(1));

            nf.IsBold = false;
            nf.Color = IndexedColors.Indigo.Index;
            nf.FontHeight = 22;
            nf.FontName = "Thingy";
            nf.IsItalic = false;
            nf.IsStrikeout = true;
            nf.TypeOffset = (FontSuperScript) 2;
            nf.Underline = (FontUnderlineType) 2;

            ClassicAssert.AreEqual(2, wb.NumberOfFonts);
            ClassicAssert.AreEqual(nf, wb.GetFontAt(1));

            ClassicAssert.IsTrue(
                    wb.GetFontAt(0)
                            !=
                            wb.GetFontAt(1)
            );

            // Find it now
            ClassicAssert.IsNotNull(
                    wb.FindFont(
                            false, IndexedColors.Indigo.Index, (short) 22,
                            "Thingy", false, true, (FontSuperScript) 2, (FontUnderlineType) 2
                    )
            );
            ClassicAssert.IsNotNull(
                    wb.GetStylesSource().FindFont(
                            false, new XSSFColor(IndexedColors.Indigo, new DefaultIndexedColorMap()), (short) 22,
                            "Thingy", false, true, (FontSuperScript) 2, (FontUnderlineType) 2
                    )
            );

            XSSFFont font = wb.FindFont(
                false, IndexedColors.Indigo.Index, (short) 22,
                "Thingy", false, true, (FontSuperScript) 2, (FontUnderlineType) 2
            ) as XSSFFont;
            ClassicAssert.IsNotNull(font);
            ClassicAssert.AreEqual(
                    1,
                    font.IndexAsInt
            );
            ClassicAssert.AreEqual(nf,
                    wb.FindFont(
                            false, IndexedColors.Indigo.Index, (short) 22,
                            "Thingy", false, true, (FontSuperScript) 2, (FontUnderlineType) 2
                    )
            );
            ClassicAssert.AreEqual(nf,
                    wb.GetStylesSource().FindFont(
                            false, new XSSFColor(IndexedColors.Indigo, new DefaultIndexedColorMap()), (short) 22,
                            "Thingy", false, true, (FontSuperScript) 2, (FontUnderlineType) 2
                    )
            );

            wb.Close();
        }
    }
}
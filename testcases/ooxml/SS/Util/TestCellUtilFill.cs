using System.Collections.Generic;
using System.IO;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;
using NUnit.Framework;

namespace TestCases.SS.Util
{
    [TestFixture]
    public class TestCellUtilFill
    {
        [TestCase(false)]
        [TestCase(true)]
        public void UnspecifiedFillColorsStayUnset(bool solid)
        {
            using XSSFWorkbook workbook = new XSSFWorkbook();
            ICell cell = workbook.CreateSheet().CreateRow(0).CreateCell(0);
            ICellStyle style = workbook.CreateCellStyle();
            style.BorderTop = BorderStyle.Thin;
            cell.CellStyle = style;
            Dictionary<string, object> properties = new Dictionary<string, object>
            {
                [CellUtil.LOCKED] = false
            };
            if (solid)
            {
                properties[CellUtil.FILL_PATTERN] = FillPattern.SolidForeground;
                properties[CellUtil.FILL_FOREGROUND_COLOR] = IndexedColors.Red.Index;
            }

            CellUtil.SetCellStyleProperties(cell, properties);
            using MemoryStream stream = new MemoryStream();
            workbook.Write(stream, true);
            stream.Position = 0;
            using XSSFWorkbook saved = new XSSFWorkbook(stream);
            XSSFCellStyle result = (XSSFCellStyle)saved.GetSheetAt(0).GetRow(0).GetCell(0).CellStyle;
            Assert.That(result.IsLocked, Is.False);
            Assert.That(result.BorderTop, Is.EqualTo(BorderStyle.Thin));
            Assert.That(result.FillBackgroundXSSFColor, Is.Null);
            if (solid)
            {
                Assert.That(result.FillPattern, Is.EqualTo(FillPattern.SolidForeground));
                Assert.That(result.FillForegroundColor, Is.EqualTo(IndexedColors.Red.Index));
            }
            else
            {
                Assert.That(result.FillForegroundXSSFColor, Is.Null);
            }
        }

        [Test]
        public void ExplicitAutomaticForegroundStaysDistinctFromUnset()
        {
            using XSSFWorkbook workbook = new XSSFWorkbook();
            IRow row = workbook.CreateSheet().CreateRow(0);
            ICell unset = row.CreateCell(0);
            ICell automatic = row.CreateCell(1);
            ICellStyle plain = workbook.CreateCellStyle();
            plain.FillPattern = FillPattern.Bricks;
            unset.CellStyle = plain;
            ICellStyle colored = workbook.CreateCellStyle();
            colored.FillPattern = FillPattern.Bricks;
            colored.FillForegroundColor = IndexedColors.Automatic.Index;
            automatic.CellStyle = colored;

            CellUtil.SetCellStyleProperty(unset, CellUtil.WRAP_TEXT, true);
            CellUtil.SetCellStyleProperty(automatic, CellUtil.WRAP_TEXT, true);

            using MemoryStream stream = new MemoryStream();
            workbook.Write(stream, true);
            stream.Position = 0;
            using XSSFWorkbook saved = new XSSFWorkbook(stream);
            IRow savedRow = saved.GetSheetAt(0).GetRow(0);
            XSSFCellStyle first = (XSSFCellStyle)savedRow.GetCell(0).CellStyle;
            XSSFCellStyle second = (XSSFCellStyle)savedRow.GetCell(1).CellStyle;
            Assert.That(first.WrapText && second.WrapText, Is.True);
            Assert.That(first.FillForegroundXSSFColor, Is.Null);
            Assert.That(second.FillForegroundXSSFColor?.Indexed, Is.EqualTo(IndexedColors.Automatic.Index));
            Assert.That(second.FillBackgroundXSSFColor, Is.Null);
        }

        [Test]
        public void ClonedFillColorsCanBeResetToAutomatic()
        {
            using XSSFWorkbook workbook = new XSSFWorkbook();
            ICell cell = workbook.CreateSheet().CreateRow(0).CreateCell(0);
            ICellStyle style = workbook.CreateCellStyle();
            style.FillPattern = FillPattern.Bricks;
            style.FillForegroundColor = IndexedColors.Red.Index;
            style.FillBackgroundColor = IndexedColors.Blue.Index;
            cell.CellStyle = style;
            Dictionary<string, object> properties = new Dictionary<string, object>
            {
                [CellUtil.FILL_FOREGROUND_COLOR] = IndexedColors.Automatic.Index,
                [CellUtil.FILL_BACKGROUND_COLOR] = IndexedColors.Automatic.Index
            };

            CellUtil.SetCellStyleProperties(cell, properties, cloneExistingStyles: true);

            Assert.That(cell.CellStyle.FillForegroundColor, Is.EqualTo(IndexedColors.Automatic.Index));
            Assert.That(cell.CellStyle.FillBackgroundColor, Is.EqualTo(IndexedColors.Automatic.Index));
        }
    }
}
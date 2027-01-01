using NPOI.OpenXmlFormats.Dml;
using NPOI.OpenXmlFormats.Dml.Spreadsheet;
using NPOI.SS;
using NPOI.Util;
using NPOI.XSSF.UserModel;
using NUnit.Framework;
using TestCases.SS.UserModel;

namespace TestCases.XSSF.UserModel
{
    [TestFixture]
    public class TestXSSFClientAnchor
    {
        private static XSSFClientAnchor CreateOneCellAnchor(XSSFSheet sheet, int col, int row)
        {
            CT_Marker from = new CT_Marker { col = col, row = row };
            CT_PositiveSize2D size = new CT_PositiveSize2D { cx = Units.ToEMU(100), cy = Units.ToEMU(100) };
            return new XSSFClientAnchor(sheet, from, size);
        }

        [Test]
        public void OneCellAnchorWithZeroDefaultRowHeight()
        {
            using XSSFWorkbook wb = new XSSFWorkbook();
            XSSFSheet sheet = (XSSFSheet)wb.CreateSheet();
            sheet.DefaultRowHeightInPoints = 0;
            XSSFClientAnchor anchor = CreateOneCellAnchor(sheet, 0, 0);

            BaseTestPicture.AssertCompletes(() => Assert.That(anchor.Row2, Is.EqualTo(SpreadsheetVersion.EXCEL2007.LastRowIndex)));
            Assert.That(anchor.Dy2, Is.Zero);
        }

        [Test]
        public void OneCellAnchorInLastCellStaysInSheet()
        {
            using XSSFWorkbook wb = new XSSFWorkbook();
            XSSFSheet sheet = (XSSFSheet)wb.CreateSheet();
            int lastCol = SpreadsheetVersion.EXCEL2007.LastColumnIndex;
            int lastRow = SpreadsheetVersion.EXCEL2007.LastRowIndex;
            XSSFClientAnchor anchor = CreateOneCellAnchor(sheet, lastCol, lastRow);

            Assert.That(anchor.Col2, Is.EqualTo(lastCol));
            Assert.That(anchor.Row2, Is.EqualTo(lastRow));
            Assert.That(anchor.Dy2, Is.EqualTo(Units.ToEMU(sheet.DefaultRowHeightInPoints)));
        }
    }
}

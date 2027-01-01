using NPOI.SS;
using NPOI.SS.UserModel;
using NPOI.XSSF;
using NPOI.XSSF.Streaming;
using NUnit.Framework;
using TestCases.SS.UserModel;
using TestCases.XSSF.UserModel;

namespace TestCases.XSSF.Streaming
{
    [TestFixture]
    public class TestSXSSFPicture
    {
        [Test]
        public void ResizeWithZeroDefaultRowHeight()
        {
            using SXSSFWorkbook wb = new SXSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            sheet.DefaultRowHeightInPoints = 0;
            IPicture pict = BaseTestPicture.CreatePicture(sheet, 0, 0);

            BaseTestPicture.AssertCompletes(() => pict.Resize());

            Assert.That(pict.ClientAnchor.Row2, Is.EqualTo(SpreadsheetVersion.EXCEL2007.LastRowIndex));
            Assert.That(pict.ClientAnchor.Dy2, Is.Zero);
        }

        [Test]
        public void ResizeInLastCellStaysInSheet()
        {
            using SXSSFWorkbook wb = new SXSSFWorkbook();
            int lastCol = SpreadsheetVersion.EXCEL2007.LastColumnIndex;
            int lastRow = SpreadsheetVersion.EXCEL2007.LastRowIndex;
            IPicture pict = BaseTestPicture.CreatePicture(wb.CreateSheet(), lastCol, lastRow);

            pict.Resize();

            using IWorkbook reopened = SXSSFITestDataProvider.instance.WriteOutAndReadBack(wb);
            IPicture saved = BaseTestPicture.GetSinglePicture(reopened);
            IClientAnchor anchor = saved.ClientAnchor;
            Assert.That(anchor.Col2, Is.EqualTo(lastCol));
            Assert.That(anchor.Row2, Is.EqualTo(lastRow));
            Assert.That(anchor.Dx2, Is.GreaterThan(0));
            Assert.That(anchor.Dy2, Is.GreaterThan(0));
            TestXSSFPicture.AssertExtent(saved, anchor.Dx2, anchor.Dy2);
        }
    }
}

using NPOI.SS;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;
using NUnit.Framework;
using TestCases.SS.UserModel;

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
    }
}

using NPOI.XSSF.UserModel;
using NUnit.Framework;

namespace TestCases.XSSF.UserModel
{
    [TestFixture]
    public class TestXSSFSheetDefaultRowHeight
    {
        // 14.15f is 14.149999618..., so an exact float-to-decimal cast (.NET 11) truncates to one twip less.
        [TestCase(14.15f, (short)283)]
        [TestCase(12.15f, (short)243)]
        [TestCase(0.35f, (short)7)]
        [TestCase(15f, (short)300)]
        public void DefaultRowHeight_InTwips_MatchesNet10(float points, short expectedTwips)
        {
            using var workbook = new XSSFWorkbook();
            var sheet = (XSSFSheet)workbook.CreateSheet();
            sheet.DefaultRowHeightInPoints = points;

            Assert.That(sheet.DefaultRowHeight, Is.EqualTo(expectedTwips));
        }
    }
}

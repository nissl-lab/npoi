using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NUnit.Framework;

namespace TestCases.SS.Formula.Functions
{
    [TestFixture]
    public class TestHlookup
    {
        //https://support.microsoft.com/en-us/office/hlookup-function-a3034eec-b719-4ba3-bb65-e1ad662ed95f
        [Test]
        public void TestMicrosoftExample1()
        {
            using(HSSFWorkbook wb = initWorkbook1())
            {
                HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
                ICell cell = wb.GetSheetAt(0).GetRow(0).CreateCell(12);
                SS.Util.Utils.AssertDouble(fe, cell, "HLOOKUP(\"Axles\",A1:C4,2,TRUE)", 4, 0);
                SS.Util.Utils.AssertDouble(fe, cell, "HLOOKUP(\"Bearings\",A1:C4,3,FALSE)", 7, 0);
                SS.Util.Utils.AssertDouble(fe, cell, "HLOOKUP(\"B\",A1:C4,3,TRUE)", 5, 0);
                SS.Util.Utils.AssertDouble(fe, cell, "HLOOKUP(\"Bolts\",A1:C4,4)", 11, 0);
            }
        }

        [Test]
        public void TestRangeLookupIsTrueByDefault()
        {
            using(HSSFWorkbook wb = initWorkbook1())
            {
                HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
                ICell cell = wb.GetSheetAt(0).GetRow(0).CreateCell(12);
                SS.Util.Utils.AssertDouble(fe, cell, "HLOOKUP(\"B\",A1:C4,3)", 5, 0);
                SS.Util.Utils.AssertError(fe, cell, "HLOOKUP(\"A\",A1:C4,3)", FormulaError.NA);
                SS.Util.Utils.AssertError(fe, cell, "HLOOKUP(\"Bolts\",A1:C4,5)", FormulaError.REF);
            }
        }

        [Test]
        public void TestEmptyRangeLookupIsFalse()
        {
            using(HSSFWorkbook wb = initWorkbook1())
            {
                HSSFFormulaEvaluator fe = new HSSFFormulaEvaluator(wb);
                ICell cell = wb.GetSheetAt(0).GetRow(0).CreateCell(12);
                SS.Util.Utils.AssertDouble(fe, cell, "HLOOKUP(\"Bolts\",A1:C4,4,)", 11, 0);
                SS.Util.Utils.AssertError(fe, cell, "HLOOKUP(\"B\",A1:C4,3,)", FormulaError.NA);
            }
        }

        private HSSFWorkbook initWorkbook1()
        {
            HSSFWorkbook wb = new HSSFWorkbook();
            ISheet sheet = wb.CreateSheet();
            SS.Util.Utils.AddRow(sheet, 0, "Axles", "Bearings", "Bolts");
            SS.Util.Utils.AddRow(sheet, 1, 4, 4, 9);
            SS.Util.Utils.AddRow(sheet, 2, 5, 7, 10);
            SS.Util.Utils.AddRow(sheet, 3, 6, 8, 11);
            return wb;
        }
    }
}

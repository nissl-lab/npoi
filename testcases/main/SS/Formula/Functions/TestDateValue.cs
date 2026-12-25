using NPOI.SS.Formula.Eval;
using NPOI.SS.Formula.Functions;
using NUnit.Framework;using NUnit.Framework.Legacy;
using System;
using System.Collections.Generic;
using System.Text;

namespace TestCases.SS.Formula.Functions
{
	[TestFixture]
	public class TestDateValue
	{
		private ValueEval invokeDateValue(ValueEval text)
		{
			return new DateValue().Evaluate(0, 0, text);
		}

		private void confirmDateValue(ValueEval text, double expected)
		{
			ValueEval result = invokeDateValue(text);
			ClassicAssert.IsTrue(result is NumberEval);
			ClassicAssert.AreEqual(expected, ((NumberEval)result).NumberValue, 0.0001);
		}

		private void confirmDateValue(ValueEval text, ErrorEval expected)
		{
			ValueEval result = invokeDateValue(text);
			ClassicAssert.IsTrue(result is ErrorEval);
			ClassicAssert.AreEqual(expected.ErrorCode, ((ErrorEval)result).ErrorCode);
		}
		[Test]
		public void TestDateValues()
		{
			confirmDateValue(new StringEval("2020-02-01"), 43862);
			confirmDateValue(new StringEval("01-02-2020"), 43862);
			confirmDateValue(new StringEval("2020-FEB-01"), 43862);
			confirmDateValue(new StringEval("2020-Feb-01"), 43862);
			confirmDateValue(new StringEval("2020-FEBRUARY-01"), 43862);
			//confirmDateValue(new StringEval("FEB-01"), 43862);
			confirmDateValue(new StringEval("2/1/2020"), 43862);
			//confirmDateValue(new StringEval("2/1"), 43862);
			confirmDateValue(new StringEval("2020/2/1"), 43862);
			confirmDateValue(new StringEval("2020/FEB/1"), 43862);
			confirmDateValue(new StringEval("FEB/1/2020"), 43862);
			confirmDateValue(new StringEval("2020/02/01"), 43862);

			confirmDateValue(new StringEval(""), ErrorEval.VALUE_INVALID);
			confirmDateValue(BlankEval.instance, ErrorEval.VALUE_INVALID);

			confirmDateValue(new StringEval("non-date text"), ErrorEval.VALUE_INVALID);
		}

		[Test]
		public void TestDateValueEmptyAndBlankFormula()
		{
			using (NPOI.HSSF.UserModel.HSSFWorkbook wb = new NPOI.HSSF.UserModel.HSSFWorkbook())
			{
				NPOI.SS.UserModel.ISheet sheet = wb.CreateSheet();
				NPOI.SS.UserModel.IRow row = sheet.CreateRow(0);
				NPOI.SS.UserModel.ICell emptyFormula = row.CreateCell(0);
				emptyFormula.CellFormula = "DATEVALUE(\"\")";
				NPOI.SS.UserModel.ICell blankRefFormula = row.CreateCell(1);
				blankRefFormula.CellFormula = "DATEVALUE(C1)";

				NPOI.HSSF.UserModel.HSSFFormulaEvaluator evaluator = new NPOI.HSSF.UserModel.HSSFFormulaEvaluator(wb);
				NPOI.SS.UserModel.CellValue emptyResult = evaluator.Evaluate(emptyFormula);
				NPOI.SS.UserModel.CellValue blankRefResult = evaluator.Evaluate(blankRefFormula);

				ClassicAssert.AreEqual(NPOI.SS.UserModel.CellType.Error, emptyResult.CellType);
				ClassicAssert.AreEqual(ErrorEval.VALUE_INVALID.ErrorCode, emptyResult.ErrorValue);
				ClassicAssert.AreEqual(NPOI.SS.UserModel.CellType.Error, blankRefResult.CellType);
				ClassicAssert.AreEqual(ErrorEval.VALUE_INVALID.ErrorCode, blankRefResult.ErrorValue);
			}
		}
	}
}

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

namespace TestCases.SS.Formula.Functions
{

    using NPOI.SS.Formula.Eval;
    using NUnit.Framework;using NUnit.Framework.Legacy;
    using NPOI.SS.Formula.Functions;
    using NPOI.HSSF.UserModel;
    using NPOI.SS.UserModel;
    using NPOI.Util;

    /**
     * Test cases for SUMPRODUCT()
     *
     * @author Josh Micich
     */
    [TestFixture]
    public class TestSumproduct
    {

        private static ValueEval invokeSumproduct(ValueEval[] args)
        {
            // srcCellRow and srcCellColumn are ignored by SUMPRODUCT
            return new Sumproduct().Evaluate(args, -1, (short)-1);
        }
        private static void ConfirmDouble(double expected, ValueEval actualEval)
        {
            if (!(actualEval is NumericValueEval))
            {
                Assert.Fail("Expected numeric result");
            }
            NumericValueEval nve = (NumericValueEval)actualEval;
            ClassicAssert.AreEqual(expected, nve.NumberValue, 0);
        }
        [Test]
        public void TestScalarSimple()
        {

            RefEval refEval = EvalFactory.CreateRefEval("A1", new NumberEval(3));
            ValueEval[] args = {
			refEval,
			new NumberEval(2),
		};
            ValueEval result = invokeSumproduct(args);
            ConfirmDouble(6D, result);
        }
        [Test]
        public void TestAreaSimple()
        {
            ValueEval[] aValues = {
			new NumberEval(2),
			new NumberEval(4),
			new NumberEval(5),
		};
            ValueEval[] bValues = {
			new NumberEval(3),
			new NumberEval(6),
			new NumberEval(7),
		};
            AreaEval aeA = EvalFactory.CreateAreaEval("A1:A3", aValues);
            AreaEval aeB = EvalFactory.CreateAreaEval("B1:B3", bValues);

            ValueEval[] args = { aeA, aeB, };
            ValueEval result = invokeSumproduct(args);
            ConfirmDouble(65D, result);
        }

        /**
         * For scalar products, the terms may be 1x1 area refs
         */
        [Test]
        public void TestOneByOneArea()
        {

            AreaEval ae = EvalFactory.CreateAreaEval("A1:A1", new ValueEval[] { new NumberEval(7), });

            ValueEval[] args = {
				ae,
				new NumberEval(2),
			};
            ValueEval result = invokeSumproduct(args);
            ConfirmDouble(14D, result);
        }
        [Test]
        public void TestOverflowIsNumError()
        {
            ValueEval[] args = { new NumberEval(1E200), new NumberEval(1E200) };
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, invokeSumproduct(args));

            AreaEval aeA = EvalFactory.CreateAreaEval("A1:A2", new ValueEval[] { new NumberEval(1E200), new NumberEval(1) });
            AreaEval aeB = EvalFactory.CreateAreaEval("B1:B2", new ValueEval[] { new NumberEval(1E200), new NumberEval(1) });
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, invokeSumproduct(new ValueEval[] { aeA, aeB }));

            aeA = EvalFactory.CreateAreaEval("A1:A2", new ValueEval[] { new NumberEval(1E200), new NumberEval(-1E200) });
            aeB = EvalFactory.CreateAreaEval("B1:B2", new ValueEval[] { new NumberEval(1E200), new NumberEval(1E200) });
            ClassicAssert.AreEqual(ErrorEval.NUM_ERROR, invokeSumproduct(new ValueEval[] { aeA, aeB }));
        }
        [Test]
        public void TestMismatchAreaDimensions()
        {

            AreaEval aeA = EvalFactory.CreateAreaEval("A1:A3", new ValueEval[3]);
            AreaEval aeB = EvalFactory.CreateAreaEval("B1:D1", new ValueEval[3]);

            ValueEval[] args;
            args = new ValueEval[] { aeA, aeB, };
            ClassicAssert.AreEqual(ErrorEval.VALUE_INVALID, invokeSumproduct(args));

            args = new ValueEval[] { aeA, new NumberEval(5), };
            ClassicAssert.AreEqual(ErrorEval.VALUE_INVALID, invokeSumproduct(args));
        }
        [Test]
        public void TestAreaWithErrorCell()
        {
            ValueEval[] aValues = {
			ErrorEval.REF_INVALID,
			null,
		};
            AreaEval aeA = EvalFactory.CreateAreaEval("A1:A2", aValues);
            AreaEval aeB = EvalFactory.CreateAreaEval("B1:B2", new ValueEval[2]);

            ValueEval[] args = { aeA, aeB, };
            ClassicAssert.AreEqual(ErrorEval.REF_INVALID, invokeSumproduct(args));
        }

        /// <summary>
        /// A1:A4 = 1, 2, 3, 4; B1:B4 = 10, 20, 30, 40; C1:C4 = yes, no, yes, no; D1:D4 = TRUE, FALSE, TRUE, (empty)
        /// </summary>
        private static ISheet CreateSheet()
        {
            ISheet sheet = new HSSFWorkbook().CreateSheet();
            for (int i = 0; i < 4; i++)
            {
                IRow row = sheet.CreateRow(i);
                row.CreateCell(0).SetCellValue(i + 1);
                row.CreateCell(1).SetCellValue((i + 1) * 10);
                row.CreateCell(2).SetCellValue(i % 2 == 0 ? "yes" : "no");
                if (i < 3)
                {
                    row.CreateCell(3).SetCellValue(i % 2 == 0);
                }
            }
            return sheet;
        }

        private static CellValue Evaluate(ISheet sheet, string formula, int rowIndex)
        {
            IRow row = sheet.GetRow(rowIndex) ?? sheet.CreateRow(rowIndex);
            ICell cell = row.CreateCell(6);
            cell.SetCellFormula(formula);
            return sheet.Workbook.GetCreationHelper().CreateFormulaEvaluator().Evaluate(cell);
        }

        /// <summary>
        /// POI bugs 60848 and 65907. Expected values are from Excel.
        /// </summary>
        [TestCase("SUMPRODUCT(--(A1:A4))", 10)]
        [TestCase("SUMPRODUCT(-A1:A4,B1:B4)", -300)]
        [TestCase("SUMPRODUCT(--(A1:A4>=3))", 2)]
        [TestCase("SUMPRODUCT(--(A1:A4>=2),B1:B4)", 90)]
        [TestCase("SUMPRODUCT(B1:B4,--(A1:A4>=2))", 90)]
        [TestCase("SUMPRODUCT(A1:A4*B1:B4)", 300)]
        [TestCase("SUMPRODUCT(B1:B4/A1:A4-1)", 36)]
        [TestCase("SUMPRODUCT(A1:A4^2+1)", 34)]
        [TestCase("SUMPRODUCT((A1:A4=A2)*B1:B4)", 20)]
        [TestCase("SUMPRODUCT((C1:C4=\"yes\")*B1:B4)", 40)]
        [TestCase("SUMPRODUCT((C1:C4=\"yes\")*(A1:A4>1)*B1:B4)", 30)]
        [TestCase("SUMPRODUCT((C1:C4&A1:A4=\"yes3\")*B1:B4)", 30)]
        [TestCase("SUMPRODUCT(B1:B4%)", 1)]
        [TestCase("SUMPRODUCT(+B1:B4)", 100)]
        [TestCase("SUMPRODUCT(SUM(A1:A4*2),1)", 20)]
        [TestCase("SUMPRODUCT(SUM(A1:A4*2)*B1:B4)", 2000)]
        [TestCase("SUMPRODUCT(A1:A4*B1:B4)/SUM(B1:B4)", 3)]
        [TestCase("SUMPRODUCT(SUMPRODUCT(A1:A4*2)*B1:B4)", 2000)]
        [TestCase("SUMPRODUCT( ( A1:A4 ) * 2 )", 20)]
        public void TestOperatorsWorkOnEveryElement(string formula, double expected)
        {
            // next to the data, where an area used to be reduced to one cell, and below it
            foreach (int rowIndex in new int[] { 1, 9 })
            {
                CellValue value = Evaluate(CreateSheet(), formula, rowIndex);
                ClassicAssert.AreEqual(CellType.Numeric, value.CellType, formula + " in row " + rowIndex);
                ClassicAssert.AreEqual(expected, value.NumberValue, 1e-9, formula + " in row " + rowIndex);
            }
        }

        /// <summary>
        /// Excel counts only numbers, so the result of a comparison is zero until it is used in a calculation.
        /// </summary>
        [TestCase("SUMPRODUCT(A1:A4>=3)", 0)]
        [TestCase("SUMPRODUCT(A1:A4>=3,B1:B4)", 0)]
        [TestCase("SUMPRODUCT(D1:D4)", 0)]
        [TestCase("SUMPRODUCT(+D1:D4)", 0)]
        [TestCase("SUMPRODUCT(--D1:D4)", 2)]
        [TestCase("SUMPRODUCT(D1:D4*B1:B4)", 40)]
        [TestCase("SUMPRODUCT(TRUE,3)", 0)]
        [TestCase("SUMPRODUCT((+TRUE&A1:A4=\"TRUE2\")*B1:B4)", 20)]
        public void TestBooleansAreZero(string formula, double expected)
        {
            CellValue value = Evaluate(CreateSheet(), formula, 1);
            ClassicAssert.AreEqual(CellType.Numeric, value.CellType, formula);
            ClassicAssert.AreEqual(expected, value.NumberValue, 1e-9, formula);
        }

        /// <summary>
        /// Formulas with anything else, such as other functions, names and array constants, are evaluated as
        /// before. Many functions use only one element of an area, which would give a wrong number without any warning.
        /// </summary>
        [TestCase("SUMPRODUCT(ISNUMBER(FIND(\"y\",C1:C4))*B1:B4)")]
        [TestCase("SUMPRODUCT(--(LEFT(C1:C4,1)=\"y\"))")]
        [TestCase("SUMPRODUCT(ROW(A1:A4)*B1:B4)")]
        [TestCase("SUMPRODUCT(LEN(ISNUMBER(A1:A4))*B1:B4)")]
        [TestCase("SUMPRODUCT(IFERROR(A1:A4,0)*B1:B4)")]
        [TestCase("SUMPRODUCT(ABS(A1:A4*-1)*B1:B4)")]
        [TestCase("SUMPRODUCT(LEN(OFFSET(A1,0,0,4,1))*B1:B4)")]
        [TestCase("SUMPRODUCT(LEN(INDIRECT(\"A1:A4\"))*B1:B4)")]
        [TestCase("SUMPRODUCT(A1:A4*B1:B4)+RANK(1,(A1,A2))")]
        [TestCase("SUMPRODUCT(IF(A1:A4>1,1,0)*B1:B4)")]
        [TestCase("SUMPRODUCT(ROW(A1:A4)*1)+SUMPRODUCT(A1:A4*B1:B4)")]
        [TestCase("SUMPRODUCT(A1:A4*B1:B4)+SUMPRODUCT(ROW(A1:A4)*1)")]
        [TestCase("SUMPRODUCT(MAX(A1:A4*B1:B4))")]
        [TestCase("IFERROR(SUMPRODUCT(A1:A4*B1:B4),0)")]
        [TestCase("SUMPRODUCT(LARGE(A1:A4,{1;2})*B1:B2)")]
        [TestCase("SUMPRODUCT(A1:A4*{1;2;3;4})")]
        [TestCase("SUMPRODUCT(A1:A4^0)")]
        [TestCase("SUMPRODUCT(A1:A4^A1)")]
        [TestCase("SUMPRODUCT(A1:A4*B1:B4)/COUNT(A1:A4)")]
        public void TestUnsupportedFunctionsStillThrow(string formula)
        {
            Assert.Throws<RuntimeException>(() => Evaluate(CreateSheet(), formula, 9), formula);
        }

        /// <summary>
        /// These used to throw, which also stopped EvaluateAll() for the whole workbook.
        /// </summary>
        [TestCase("SUMPRODUCT(1/0)", "#DIV/0!")]
        [TestCase("SUMPRODUCT(B1:B4/(A1:A4-1))", "#DIV/0!")]
        [TestCase("SUMPRODUCT(A1:A4*C1:C4)", "#VALUE!")]
        [TestCase("SUMPRODUCT(B1:B4*2,1/0)", "#DIV/0!")]
        [TestCase("SUMPRODUCT(B1:B4*C1:C4,1/0)", "#DIV/0!")]
        [TestCase("SUMPRODUCT(B1:B4*C1:C4,B1:B4/0)", "#VALUE!")]
        [TestCase("SUMPRODUCT(B1:B4/0,A9)", "#VALUE!")]
        [TestCase("SUMPRODUCT(C1:C4*(1/0))", "#VALUE!")]
        public void TestErrorsAreReturned(string formula, string expected)
        {
            ISheet sheet = CreateSheet();
            CellValue value = Evaluate(sheet, formula, 9);
            ClassicAssert.AreEqual(CellType.Error, value.CellType, formula);
            ClassicAssert.AreEqual(expected, FormulaError.ForInt(value.ErrorValue).String, formula);
            sheet.Workbook.GetCreationHelper().CreateFormulaEvaluator().EvaluateAll();
        }

        /// <summary>
        /// An operator outside SUMPRODUCT and INDEX still takes the value of its own row.
        /// </summary>
        [TestCase("A1:A4*2", 4)]
        [TestCase("SUM(A1:A4*2)", 4)]
        [TestCase("A1:A4*2+SUMPRODUCT(A1:A4,B1:B4)", 304)]
        [TestCase("SUMPRODUCT(A1:A4*2)+A1:A4*3", 26)]
        [TestCase("SUM(A1:A4*2)+SUMPRODUCT(B1:B4)", 104)]
        [TestCase("INDEX(A1:A4*B1:B4,3)", 90)]
        [TestCase("INDEX(NOT(A1:A4>1)*1,1)", 1)]
        [TestCase("INDEX(MMULT(A1:A4*2,{1,1}),3,1)", 6)]
        [TestCase("INDEX(B1:B4,LEN(C1:C4&\"x\"))", 30)]
        [TestCase("INDEX(B1:B4,MAX(A1:A4*1))", 20)]
        [TestCase("SUMPRODUCT(IF(A1:A4>1,5,7))", 5)]
        public void TestOperatorsOutsideUseTheFormulaRow(string formula, double expected)
        {
            CellValue value = Evaluate(CreateSheet(), formula, 1);
            ClassicAssert.AreEqual(CellType.Numeric, value.CellType, formula);
            ClassicAssert.AreEqual(expected, value.NumberValue, 1e-9, formula);
        }
    }

}
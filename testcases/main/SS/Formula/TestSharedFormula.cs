/* ====================================================================
   Licensed to the Apache Software Foundation (ASF) under one or more
   contributor license agreements.  See the NOTICE file distributed with
   this work for additional information regarding copyright ownership.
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

namespace TestCases.SS.Formula
{
    using NPOI.SS;
    using NPOI.SS.Formula;
    using NPOI.SS.Formula.PTG;
    using NPOI.Util;
    using NUnit.Framework;
    using NUnit.Framework.Legacy;

    /// <summary>
    /// Tests <see cref="SharedFormula.ConvertSharedFormulas"/>: relative references are moved to the
    /// cell the shared formula is being resolved for, and a reference to another sheet must stay a
    /// reference to that sheet.
    /// </summary>
    [TestFixture]
    public class TestSharedFormula
    {
        private const int ROW_AND_COL_RELATIVE = 0xC000;

        // a tRefN token: signed row offset, column offset with the relative flags
        private static RefNPtg RefN(int rowOffset, int colOffset)
        {
            byte[] data = {
                (byte)rowOffset, (byte)(rowOffset >> 8),
                (byte)colOffset, (byte)((colOffset >> 8) | (ROW_AND_COL_RELATIVE >> 8))
            };
            return new RefNPtg(new LittleEndianByteArrayInputStream(data));
        }

        // a tAreaN token covering a single-column range of the given number of rows, starting at the given offset
        private static AreaNPtg AreaN(int firstRowOffset, int rows, int colOffset)
        {
            int lastRowOffset = firstRowOffset + rows - 1;
            byte[] data = {
                (byte)firstRowOffset, (byte)(firstRowOffset >> 8),
                (byte)lastRowOffset, (byte)(lastRowOffset >> 8),
                (byte)colOffset, (byte)((colOffset >> 8) | (ROW_AND_COL_RELATIVE >> 8)),
                (byte)colOffset, (byte)((colOffset >> 8) | (ROW_AND_COL_RELATIVE >> 8))
            };
            return new AreaNPtg(new LittleEndianByteArrayInputStream(data));
        }

        private static SheetIdentifier Sheet(string name)
        {
            return new SheetIdentifier(null, new NameIdentifier(name, false));
        }

        [Test]
        public void RelativeReferencesBecomePlainReferencesAtTheTargetCell()
        {
            // shared formula "=B1+SUM(A1:A3)" written relative to its master cell (HSSF encodes it
            // with tRefN/tAreaN offsets), resolved for the cell in row 5, column 2
            Ptg[] shared = { RefN(-1, 1), AreaN(-1, 3, -1), AddPtg.instance };
            Ptg[] converted = new SharedFormula(SpreadsheetVersion.EXCEL97).ConvertSharedFormulas(shared, 5, 2);

            ClassicAssert.IsInstanceOf<RefPtg>(converted[0]);
            RefPtg refPtg = (RefPtg)converted[0];
            ClassicAssert.AreEqual(4, refPtg.Row);
            ClassicAssert.AreEqual(3, refPtg.Column);
            ClassicAssert.IsTrue(refPtg.IsRowRelative);
            ClassicAssert.IsTrue(refPtg.IsColRelative);

            ClassicAssert.IsInstanceOf<AreaPtg>(converted[1]);
            AreaPtg areaPtg = (AreaPtg)converted[1];
            ClassicAssert.AreEqual(4, areaPtg.FirstRow);
            ClassicAssert.AreEqual(6, areaPtg.LastRow);
            ClassicAssert.AreEqual(1, areaPtg.FirstColumn);
            ClassicAssert.AreEqual(1, areaPtg.LastColumn);

            ClassicAssert.AreEqual(AddPtg.instance, converted[2]);
        }

        [Test]
        public void XssfReferencesToOtherSheetsKeepTheirSheet()
        {
            // XSSF stores the master's text and parses it to Ref3DPxg/Area3DPxg with the master's
            // coordinates; the conversion for a dependent cell gets the offset from the master
            Ref3DPxg relativeRef = new Ref3DPxg(Sheet("Prices"), "B2");
            Area3DPxg absoluteArea = new Area3DPxg(Sheet("Prices"), "$A$2:$B$4");
            Area3DPxg relativeArea = new Area3DPxg(Sheet("Prices"), "A2:B4");
            Ptg[] shared = { relativeRef, absoluteArea, relativeArea };

            // dependent cell two rows below and one column right of the master
            Ptg[] converted = new SharedFormula(SpreadsheetVersion.EXCEL2007).ConvertSharedFormulas(shared, 2, 1);

            ClassicAssert.IsInstanceOf<Ref3DPxg>(converted[0]);
            Ref3DPxg ref3DPxg = (Ref3DPxg)converted[0];
            ClassicAssert.AreNotSame(relativeRef, ref3DPxg);
            ClassicAssert.AreEqual("Prices", ref3DPxg.SheetName);
            ClassicAssert.AreEqual(3, ref3DPxg.Row);
            ClassicAssert.AreEqual(2, ref3DPxg.Column);
            ClassicAssert.AreEqual("Prices!C4", ref3DPxg.ToFormulaString());

            ClassicAssert.IsInstanceOf<Area3DPxg>(converted[1]);
            ClassicAssert.AreEqual("Prices!$A$2:$B$4", converted[1].ToFormulaString());

            ClassicAssert.IsInstanceOf<Area3DPxg>(converted[2]);
            ClassicAssert.AreEqual("Prices!B4:C6", converted[2].ToFormulaString());
            // the originals are untouched
            ClassicAssert.AreEqual("Prices!B2", relativeRef.ToFormulaString());
            ClassicAssert.AreEqual("Prices!A2:B4", relativeArea.ToFormulaString());
        }

        [Test]
        public void ReferencesToOtherWorkbooksAndSheetRangesAreKept()
        {
            SheetIdentifier sheets = new SheetRangeIdentifier(null, new NameIdentifier("Jan", false), new NameIdentifier("Dec", false));
            Ptg[] shared = { new Ref3DPxg(1, sheets, "A1"), new Area3DPxg(1, sheets, "A1:B$2") };

            Ptg[] converted = new SharedFormula(SpreadsheetVersion.EXCEL2007).ConvertSharedFormulas(shared, 1, 1);

            ClassicAssert.AreEqual("[1]Jan:Dec!B2", converted[0].ToFormulaString());
            ClassicAssert.AreEqual("[1]Jan:Dec!B2:C$2", converted[1].ToFormulaString());
        }

        [Test]
        public void ReferencesToOtherSheetsWrapAroundAndStaySorted()
        {
            // as without a sheet, a cell beyond the last row or column wraps around, and an area
            // whose relative row has passed the absolute one is put in order
            Ptg[] shared = {
                new Ref3DPxg(Sheet("Prices"), "XFD1048576"),
                new Area3DPxg(Sheet("Prices"), "A1:A$3")
            };

            Ptg[] converted = new SharedFormula(SpreadsheetVersion.EXCEL2007).ConvertSharedFormulas(shared, 5, 1);

            ClassicAssert.AreEqual("Prices!A5", converted[0].ToFormulaString());
            ClassicAssert.AreEqual("Prices!B$3:B6", converted[1].ToFormulaString());
        }

        [Test]
        public void HssfReferencesToOtherSheetsKeepTheirSheet()
        {
            Ref3DPtg ref3D = new Ref3DPtg("B2", 7);
            Area3DPtg area3D = new Area3DPtg("$A$2:$B$4", 7);
            Ptg[] shared = { ref3D, area3D };

            Ptg[] converted = new SharedFormula(SpreadsheetVersion.EXCEL97).ConvertSharedFormulas(shared, 1, 0);

            ClassicAssert.IsInstanceOf<Ref3DPtg>(converted[0]);
            Ref3DPtg ref3DPtg = (Ref3DPtg)converted[0];
            ClassicAssert.AreEqual(7, ref3DPtg.ExternSheetIndex);
            ClassicAssert.AreEqual(2, ref3DPtg.Row);
            ClassicAssert.AreEqual(1, ref3DPtg.Column);

            ClassicAssert.IsInstanceOf<Area3DPtg>(converted[1]);
            Area3DPtg area3DPtg = (Area3DPtg)converted[1];
            ClassicAssert.AreEqual(7, area3DPtg.ExternSheetIndex);
            ClassicAssert.AreEqual(1, area3DPtg.FirstRow);
            ClassicAssert.AreEqual(3, area3DPtg.LastRow);
            ClassicAssert.AreEqual(0, area3DPtg.FirstColumn);
            ClassicAssert.AreEqual(1, area3DPtg.LastColumn);
        }

        [Test]
        public void OperandClassIsPreserved()
        {
            Ref3DPxg ref3DPxg = new Ref3DPxg(Sheet("Prices"), "B2");
            ref3DPxg.PtgClass = Ptg.CLASS_VALUE;
            Area3DPxg area3DPxg = new Area3DPxg(Sheet("Prices"), "A2:B4");
            area3DPxg.PtgClass = Ptg.CLASS_ARRAY;
            RefNPtg refN = RefN(0, 0);
            refN.PtgClass = Ptg.CLASS_ARRAY;
            Ptg[] shared = { ref3DPxg, area3DPxg, refN };

            Ptg[] converted = new SharedFormula(SpreadsheetVersion.EXCEL2007).ConvertSharedFormulas(shared, 0, 0);
            ClassicAssert.AreEqual(Ptg.CLASS_VALUE, converted[0].PtgClass);
            ClassicAssert.AreEqual(Ptg.CLASS_ARRAY, converted[1].PtgClass);
            ClassicAssert.AreEqual(Ptg.CLASS_ARRAY, converted[2].PtgClass);
        }
    }
}
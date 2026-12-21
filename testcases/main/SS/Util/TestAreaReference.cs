using NPOI.SS;
using NPOI.SS.Util;
using NUnit.Framework;using NUnit.Framework.Legacy;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace TestCases.SS.Util
{
    [TestFixture]
    public class TestAreaReference
    {
        [Test]
        public void TestWholeColumn()
        {
            AreaReference oldStyle = AreaReference.GetWholeColumn(SpreadsheetVersion.EXCEL97, "A", "B");
            ClassicAssert.AreEqual(0, oldStyle.FirstCell.Col);
            ClassicAssert.AreEqual(0, oldStyle.FirstCell.Row);
            ClassicAssert.AreEqual(1, oldStyle.LastCell.Col);
            ClassicAssert.AreEqual(SpreadsheetVersion.EXCEL97.LastRowIndex, oldStyle.LastCell.Row);
            ClassicAssert.IsTrue(oldStyle.IsWholeColumnReference());

            AreaReference oldStyleNonWholeColumn = new AreaReference("A1:B23", SpreadsheetVersion.EXCEL97);
            ClassicAssert.IsFalse(oldStyleNonWholeColumn.IsWholeColumnReference());

            AreaReference newStyle = AreaReference.GetWholeColumn(SpreadsheetVersion.EXCEL2007, "A", "B");
            ClassicAssert.AreEqual(0, newStyle.FirstCell.Col);
            ClassicAssert.AreEqual(0, newStyle.FirstCell.Row);
            ClassicAssert.AreEqual(1, newStyle.LastCell.Col);
            ClassicAssert.AreEqual(SpreadsheetVersion.EXCEL2007.LastRowIndex, newStyle.LastCell.Row);
            ClassicAssert.IsTrue(newStyle.IsWholeColumnReference());

            AreaReference newStyleNonWholeColumn = new AreaReference("A1:B23", SpreadsheetVersion.EXCEL2007);
            ClassicAssert.IsFalse(newStyleNonWholeColumn.IsWholeColumnReference());
        }
        [Test]
        public void TestWholeRow()
        {
            AreaReference oldStyle = AreaReference.GetWholeRow(SpreadsheetVersion.EXCEL97, "1", "2");
            ClassicAssert.AreEqual(0, oldStyle.FirstCell.Col);
            ClassicAssert.AreEqual(0, oldStyle.FirstCell.Row);
            ClassicAssert.AreEqual(SpreadsheetVersion.EXCEL97.LastColumnIndex, oldStyle.LastCell.Col);
            ClassicAssert.AreEqual(1, oldStyle.LastCell.Row);

            AreaReference newStyle = AreaReference.GetWholeRow(SpreadsheetVersion.EXCEL2007, "1", "2");
            ClassicAssert.AreEqual(0, newStyle.FirstCell.Col);
            ClassicAssert.AreEqual(0, newStyle.FirstCell.Row);
            ClassicAssert.AreEqual(SpreadsheetVersion.EXCEL2007.LastColumnIndex, newStyle.LastCell.Col);
            ClassicAssert.AreEqual(1, newStyle.LastCell.Row);
        }
        [Test]
        public void TestWholeColumnStringLastRow()
        {
            AreaReference oldStyle = new AreaReference("A:B", SpreadsheetVersion.EXCEL97);
            ClassicAssert.AreEqual(SpreadsheetVersion.EXCEL97.LastRowIndex, oldStyle.LastCell.Row);

            AreaReference newStyle = new AreaReference("A:B", SpreadsheetVersion.EXCEL2007);
            ClassicAssert.AreEqual(SpreadsheetVersion.EXCEL2007.LastRowIndex, newStyle.LastCell.Row);
        }
        [Test]
        public void TestWholeColumnStringIsWholeColumnReference()
        {
            AreaReference oldStyle = new AreaReference("A:B", SpreadsheetVersion.EXCEL97);
            ClassicAssert.IsTrue(oldStyle.IsWholeColumnReference());

            AreaReference newStyle = new AreaReference("A:B", SpreadsheetVersion.EXCEL2007);
            ClassicAssert.IsTrue(newStyle.IsWholeColumnReference());
        }
        [Test]
        public void TestWholeColumnStringFormatAsString()
        {
            AreaReference oldStyle = new AreaReference("A:B", SpreadsheetVersion.EXCEL97);
            ClassicAssert.AreEqual("A:B", oldStyle.FormatAsString());

            AreaReference newStyle = new AreaReference("A:B", SpreadsheetVersion.EXCEL2007);
            ClassicAssert.AreEqual("A:B", newStyle.FormatAsString());
        }
        [TestCase("$A:$B")]
        [TestCase("$A:B")]
        [TestCase("A:$B")]
        public void TestWholeColumnStringKeepsAbsoluteMarkers(String reference)
        {
            foreach (SpreadsheetVersion version in new[] { SpreadsheetVersion.EXCEL97, SpreadsheetVersion.EXCEL2007 })
            {
                AreaReference ar = new AreaReference(reference, version);
                ClassicAssert.IsTrue(ar.IsWholeColumnReference());
                ClassicAssert.AreEqual(reference, ar.FormatAsString());

                AreaReference roundTrip = new AreaReference(ar.FormatAsString(), version);
                ClassicAssert.AreEqual(ar.FirstCell.IsColAbsolute, roundTrip.FirstCell.IsColAbsolute);
                ClassicAssert.AreEqual(ar.LastCell.IsColAbsolute, roundTrip.LastCell.IsColAbsolute);
                ClassicAssert.AreEqual(reference, roundTrip.FormatAsString());
            }
        }
        [Test]
        public void TestBoundedColumnRangeStaysBoundedInExcel2007()
        {
            AreaReference ar = new AreaReference("A$1:B$65536", SpreadsheetVersion.EXCEL2007);
            ClassicAssert.IsFalse(ar.IsWholeColumnReference());
            ClassicAssert.AreEqual("A$1:B$65536", ar.FormatAsString());
        }
    }
}

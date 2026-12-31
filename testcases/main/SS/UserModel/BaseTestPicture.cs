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

using NPOI.SS.UserModel;
using NUnit.Framework;using NUnit.Framework.Legacy;
using NPOI.Util;
using NPOI.SS.Util;
using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using TestCases.HSSF;
using SkiaSharp;

namespace TestCases.SS.UserModel
{

    /**
     * @author Yegor Kozlov
     */
    [TestFixture]
    public class BaseTestPicture
    {
        protected ITestDataProvider _testDataProvider;
        public BaseTestPicture()
            : this(TestCases.HSSF.HSSFITestDataProvider.Instance)
        { }
        protected BaseTestPicture(ITestDataProvider testDataProvider)
        {
            _testDataProvider = testDataProvider;
        }

        public void BaseTestResize(IPicture input, IPicture Compare, double scaleX, double scaleY)
        {
            input.Resize(scaleX, scaleY);

            IClientAnchor inpCA = input.ClientAnchor;
            IClientAnchor cmpCA = Compare.ClientAnchor;

            SKSizeI inpDim = ImageUtils.GetDimensionFromAnchor(input);
            SKSizeI cmpDim = ImageUtils.GetDimensionFromAnchor(Compare);

            double emuPX = Units.EMU_PER_PIXEL;

            ClassicAssert.AreEqual(inpDim.Height, cmpDim.Height, emuPX * 6, "the image height differs");
            ClassicAssert.AreEqual(inpDim.Width, cmpDim.Width, emuPX * 6, "the image width differs");
            ClassicAssert.AreEqual(inpCA.Col1, cmpCA.Col1, "the starting column differs");
            ClassicAssert.AreEqual(inpCA.Dx1, cmpCA.Dx1, 1, "the column x-offset differs");
            ClassicAssert.AreEqual(inpCA.Dy1, cmpCA.Dy1, 1, "the column y-offset differs");
            ClassicAssert.AreEqual(inpCA.Col2, cmpCA.Col2, "the ending columns differs");
            // can't compare row heights because of variable test heights

            input.Resize();
            inpDim = ImageUtils.GetDimensionFromAnchor(input);

            SKSizeI imgDim = input.GetImageDimension();

            ClassicAssert.AreEqual(imgDim.Height, inpDim.Height / emuPX, 1, "the image height differs");
            ClassicAssert.AreEqual(imgDim.Width, inpDim.Width / emuPX, 1, "the image width differs");
        }

        [Test]
        public void TestResizeNoColumns()
        {
            IWorkbook wb = _testDataProvider.CreateWorkbook();
            try
            {
                ISheet sheet = wb.CreateSheet();

                IRow row = sheet.CreateRow(0);

                HandleResize(wb, sheet, row);
            }
            finally
            {
                wb.Close();
            }
        }

        [Test]
        public void TestResizeWithColumns()
        {
            IWorkbook wb = _testDataProvider.CreateWorkbook();
            try
            {
                ISheet sheet = wb.CreateSheet();

                IRow row = sheet.CreateRow(0);
                row.CreateCell(0);

                HandleResize(wb, sheet, row);
            }
            finally
            {
                //wb.Close();
            }
        }


        [Test]
        public void ResizeWithZeroDefaultRowHeight()
        {
            using IWorkbook wb = _testDataProvider.CreateWorkbook();
            ISheet sheet = wb.CreateSheet();
            sheet.DefaultRowHeightInPoints = 0;
            IPicture pict = CreatePicture(sheet, 0, 0);

            AssertCompletes(() => pict.Resize());

            Assert.That(pict.ClientAnchor.Row2, Is.EqualTo(wb.SpreadsheetVersion.LastRowIndex));
        }

        [Test]
        public void ResizeInLastCellStaysInSheet()
        {
            using IWorkbook wb = _testDataProvider.CreateWorkbook();
            int lastCol = wb.SpreadsheetVersion.LastColumnIndex;
            int lastRow = wb.SpreadsheetVersion.LastRowIndex;
            IPicture pict = CreatePicture(wb.CreateSheet(), lastCol, lastRow);

            pict.Resize();

            using IWorkbook reopened = _testDataProvider.WriteOutAndReadBack(wb);
            IPicture saved = GetSinglePicture(reopened);
            foreach (IPicture picture in new[] { pict, saved })
            {
                IClientAnchor anchor = picture.ClientAnchor;
                Assert.That(anchor.Col2, Is.EqualTo(lastCol));
                Assert.That(anchor.Row2, Is.EqualTo(lastRow));
                Assert.That(anchor.Dx2, Is.GreaterThan(0));
                Assert.That(anchor.Dy2, Is.GreaterThan(0));
                AssertLastCellExtent(picture);
            }
        }

        /// <summary>
        /// Checks the size that is stored in addition to the anchor, if the format has one.
        /// </summary>
        protected virtual void AssertLastCellExtent(IPicture picture)
        {
        }

        public static IPicture GetSinglePicture(IWorkbook wb)
        {
            return wb.GetSheetAt(0).DrawingPatriarch.OfType<IPicture>().Single();
        }

        /// <summary>
        /// Adds a picture that is larger than a cell to the sheet.
        /// </summary>
        public static IPicture CreatePicture(ISheet sheet, int col, int row)
        {
            IWorkbook wb = sheet.Workbook;
            byte[] bytes = HSSFITestDataProvider.Instance.GetTestDataFileContent("logoKarmokar4.png");
            int pictureIdx = wb.AddPicture(bytes, PictureType.PNG);
            IClientAnchor anchor = wb.GetCreationHelper().CreateClientAnchor();
            anchor.Col1 = col;
            anchor.Row1 = row;
            return sheet.CreateDrawingPatriarch().CreatePicture(anchor, pictureIdx);
        }

        /// <summary>
        /// Fails, instead of blocking the test run, if the action doesn't come to an end.
        /// </summary>
        public static void AssertCompletes(Action action)
        {
            Task task = Task.Run(action);
            Assert.That(task.Wait(TimeSpan.FromSeconds(30)), Is.True, "the action did not complete");
        }

        private void HandleResize(IWorkbook wb, ISheet sheet, IRow row)
        {
            IDrawing<IShape> drawing = sheet.CreateDrawingPatriarch();
            ICreationHelper createHelper = wb.GetCreationHelper();

            byte[] bytes = HSSFITestDataProvider.Instance.GetTestDataFileContent("logoKarmokar4.png");

            row.HeightInPoints = (/*setter*/GetImageSize(bytes).Y);

            int pictureIdx = wb.AddPicture(bytes, PictureType.PNG);

            //add a picture shape
            IClientAnchor anchor = createHelper.CreateClientAnchor();
            //set top-left corner of the picture,
            //subsequent call of Picture#resize() will operate relative to it
            anchor.Col1 = (/*setter*/0);
            anchor.Row1 = (/*setter*/0);

            IPicture pict = drawing.CreatePicture(anchor, pictureIdx);

            //auto-size picture relative to its top-left corner
            pict.Resize();
        }

        private static SKPointI GetImageSize(byte[] image)
        {
            using SKBitmap img = SKBitmap.Decode(new MemoryStream(image));

            ClassicAssert.IsNotNull(img);

            return new SKPointI(img.Width, img.Height);
        }

    }
}






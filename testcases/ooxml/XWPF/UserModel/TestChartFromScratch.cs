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

using NPOI.OpenXmlFormats.Dml.Chart;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XDDF.UserModel.Chart;
using NPOI.XSSF.UserModel;
using NPOI.XWPF.UserModel;
using NUnit.Framework;
using NUnit.Framework.Legacy;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;

namespace TestCases.XWPF.UserModel
{
    [TestFixture]
    public class TestChartFromScratch
    {
        [Test]
        public void TestCreateChartFromScratch()
        {
            string outputDir = GetCurrentSourceDirectory();
            //string filePath = Path.Combine(outputDir, "chart-from-scratch_npoi.docx");
            string dataFilePath = Path.Combine(outputDir, "bar-chart-data.txt");

            string[] lines = File.ReadAllLines(dataFilePath, Encoding.UTF8)
                .Where(line => !string.IsNullOrWhiteSpace(line)).ToArray();
            string chartTitle = lines[0].Trim();
            string[] series = lines[1].Split(',').Select(h => h.Trim()).ToArray();
            int rowCount = lines.Length - 2;
            string[] categories = new string[rowCount];
            double[] values1 = new double[rowCount];
            double[] values2 = new double[rowCount];

            for(int i = 0; i < rowCount; i++)
            {
                string[] parts = lines[i + 2].Split(',');
                values1[i] = double.Parse(parts[0].Trim(), CultureInfo.InvariantCulture);
                values2[i] = double.Parse(parts[1].Trim(), CultureInfo.InvariantCulture);
                categories[i] = parts[2].Trim();
            }

            // 1. Create document and chart in memory stream
            using MemoryStream outStream = new();
            using(XWPFDocument doc = new())
            {
                XWPFChart chart = doc.CreateChart(XDDFChart.DEFAULT_WIDTH * 10, XDDFChart.DEFAULT_HEIGHT * 15);
                XDDFCategoryAxis bottomAxis = chart.CreateCategoryAxis(AxisPosition.Bottom);
                bottomAxis.SetTitle(series[2]);
                XDDFValueAxis leftAxis = chart.CreateValueAxis(AxisPosition.Left);
                leftAxis.SetTitle(series[0] + "," + series[1]);
                leftAxis.Crosses = AxisCrosses.AutoZero;
                leftAxis.CrossBetween = AxisCrossBetween.Between;

                int numOfPoints = categories.Length;
                string categoryDataRange = chart.FormatRange(new CellRangeAddress(1, numOfPoints, 0, 0));
                string valuesDataRange = chart.FormatRange(new CellRangeAddress(1, numOfPoints, 1, 1));
                string valuesDataRange2 = chart.FormatRange(new CellRangeAddress(1, numOfPoints, 2, 2));

                XDDFCategoryDataSource categoriesData =
                    XDDFDataSourcesFactory.FromArray(categories, categoryDataRange, 0);
                IXDDFNumericalDataSource<double> valuesData =
                    XDDFDataSourcesFactory.FromArray(values1, valuesDataRange, 1);
                IXDDFNumericalDataSource<double> valuesData2 =
                    XDDFDataSourcesFactory.FromArray(values2, valuesDataRange2, 2);
                XDDFBarChartData<string, double> bar =
                    (XDDFBarChartData<string, double>) chart.CreateData<string, double>(ChartTypes.BAR, bottomAxis,
                        leftAxis);
                XDDFBarChartData<string, double>.Series series1 =
                    (XDDFBarChartData<string, double>.Series) bar.AddSeries(categoriesData, valuesData);
                series1.SetTitle(series[0], chart.SetSheetTitle(series[0], 1));
                XDDFBarChartData<string, double>.Series series2 =
                    (XDDFBarChartData<string, double>.Series) bar.AddSeries(categoriesData, valuesData2);
                series2.SetTitle(series[1], chart.SetSheetTitle(series[1], 2));
                bar.SetVaryColors(true);
                bar.BarDirection = BarDirection.Col;
                chart.Plot(bar);

                XDDFChartLegend legend = chart.GetOrAddLegend();
                legend.Position = LegendPosition.Left;
                legend.IsOverlay = false;

                chart.SetTitleText(chartTitle);
                chart.TitleOverlay = false;

                //using FileStream outStream = new(filePath, FileMode.Create, FileAccess.Write);
                doc.Write(outStream);

            }

            // 2. Round-trip read back from memory stream and verify everything
            //using(FileStream inStream = new(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            //using(XWPFDocument readDoc = new(inStream))
            using XWPFDocument readDoc = new(new MemoryStream(outStream.ToArray()));

            // Verify document has a chart and an embedded drawing/paragraph
            List<XWPFChart> charts = readDoc.GetCharts();
            ClassicAssert.AreEqual(1, charts.Count);
            ClassicAssert.IsNotEmpty(readDoc.Paragraphs);

            XWPFChart readChart = charts[0];
            CT_Chart ctChart = readChart.GetCTChart();
            // Verify chart title and legend
            ClassicAssert.AreEqual(chartTitle, ctChart.title.tx.rich.GetPArray(0).GetRArray(0).t);
            XDDFChartLegend readLegend = readChart.GetOrAddLegend();
            ClassicAssert.AreEqual(LegendPosition.Left, readLegend.Position);
            ClassicAssert.IsFalse(readLegend.IsOverlay);
            // Verify axes
            ClassicAssert.AreEqual(2, readChart.GetAxis().Count);
            ClassicAssert.AreEqual(AxisPosition.Bottom, readChart.GetAxis()[0].Position);
            ClassicAssert.AreEqual(AxisPosition.Left, readChart.GetAxis()[1].Position);
            // Verify chart series and cached values
            List<XDDFChartData<string, double>> chartSeries = readChart.GetChartSeries<string, double>();
            ClassicAssert.AreEqual(1, chartSeries.Count);
            ClassicAssert.IsInstanceOf<XDDFBarChartData<string, double>>(chartSeries[0]);
            XDDFBarChartData<string, double> readBar = (XDDFBarChartData<string, double>)chartSeries[0];
            ClassicAssert.AreEqual(BarDirection.Col, readBar.BarDirection);
            ClassicAssert.AreEqual(2, readBar.GetSeriesCount());
            List<CT_BarChart> barCharts = readChart.GetCTChart().plotArea.barChart;
            ClassicAssert.AreEqual(1, barCharts.Count);
            // Verify Series 1 ("Countries")
            XDDFChartData<string, double>.Series readSeries1 = readBar.GetSeries(0);
            ClassicAssert.AreEqual(series[0], barCharts[0].ser[0].tx.strRef.strCache.pt[0].v);
            ClassicAssert.AreEqual(categories.Length, readSeries1.GetCategoryData().PointCount);
            ClassicAssert.AreEqual("português", readSeries1.GetCategoryData().GetPointAt(6));
            ClassicAssert.AreEqual(15.0, readSeries1.GetValuesData().GetPointAt(6));
            // Verify Series 2 ("Speakers")
            XDDFChartData<string, double>.Series readSeries2 = readBar.GetSeries(1);
            ClassicAssert.AreEqual(series[1], barCharts[0].ser[1].tx.strRef.strCache.pt[0].v);
            ClassicAssert.AreEqual(1299.0, readSeries2.GetValuesData().GetPointAt(2));
            
            // Verify embedded workbook is present and populated (not empty)
            XSSFWorkbook workbook = readChart.GetWorkbook();
            ClassicAssert.IsNotNull(workbook);
            ISheet sheet = workbook.GetSheetAt(0);
            ClassicAssert.IsNotNull(sheet);
            // Check header row and data rows in embedded xlsx
            ClassicAssert.AreEqual(series[0], sheet.GetRow(0).GetCell(1).StringCellValue);
            ClassicAssert.AreEqual(series[1], sheet.GetRow(0).GetCell(2).StringCellValue);
            ClassicAssert.AreEqual("中文", sheet.GetRow(3).GetCell(0).StringCellValue);
            ClassicAssert.AreEqual(15.0, sheet.GetRow(7).GetCell(1).NumericCellValue);
            ClassicAssert.AreEqual(442.0, sheet.GetRow(10).GetCell(2).NumericCellValue);
        }

        private static string GetCurrentSourceDirectory([CallerFilePath] string sourceFilePath = "")
        {
            return Path.GetDirectoryName(sourceFilePath)!;
        }
    }
}
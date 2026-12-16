using NPOI.OpenXmlFormats.Dml;
using NPOI.OpenXmlFormats.Dml.Chart;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XDDF.UserModel;
using NPOI.XDDF.UserModel.Chart;
using NPOI.XSSF;
using NPOI.XSSF.UserModel;
using NUnit.Framework;
using NUnit.Framework.Legacy;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml;

namespace TestCases.XSSF.UserModel.Charts
{
    public class TestXDDFBarChartData
    {
        private static readonly object[][] plotData = new object[][]
        {
            ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J"], 
            [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
        };
        
        [TestCase(BarGrouping.Stacked, ST_BarGrouping.stacked)]
        [TestCase(BarGrouping.Clustered, ST_BarGrouping.clustered)]
        [TestCase(BarGrouping.Standard, ST_BarGrouping.standard)]
        [TestCase(BarGrouping.PercentStacked, ST_BarGrouping.percentStacked)]
        public void TestSettingBarGrouping(BarGrouping barGrouping, ST_BarGrouping expectedBarGrouping)
        {
            using IWorkbook wb = new XSSFWorkbook();
            ISheet sheet = new SheetBuilder(wb, plotData).Build();
            IDrawing<IShape> drawing = sheet.CreateDrawingPatriarch();
            IClientAnchor anchor = drawing.CreateAnchor(0, 0, 0, 0, 1, 1, 10, 30);
            var chart = (drawing as XSSFDrawing).CreateChart(anchor);

            var bottomAxis = chart.CreateCategoryAxis(AxisPosition.Bottom);
            var leftAxis = chart.CreateValueAxis(AxisPosition.Left);

            var barChartData = chart.CreateData<string, double>(ChartTypes.BAR, bottomAxis,leftAxis) as XDDFBarChartData<string,double>;

            var xs =XDDFDataSourcesFactory.FromStringCellRange(sheet, CellRangeAddress.ValueOf("A1:J1"));
            var ys = XDDFDataSourcesFactory.FromNumericCellRange(sheet, CellRangeAddress.ValueOf("A2:J2"));
            barChartData.AddSeries(xs, ys);
            
            barChartData.BarGrouping = barGrouping;
            
            chart.Plot(barChartData);
            
            ClassicAssert.IsInstanceOf<XSSFChart>(chart);
            XSSFChart xssfChart = (XSSFChart)chart;
            CT_BarChart ctBarChart = xssfChart.GetCTChart().plotArea.barChart.FirstOrDefault();
            ClassicAssert.NotNull(ctBarChart);
            ClassicAssert.AreEqual(expectedBarGrouping, ctBarChart!.grouping.val);
        }
        
        [Test]
        public void TestBarGroupingBeClusteredWhenNoBarGroupingIsSet()
        {
            using IWorkbook wb = new XSSFWorkbook();
            ISheet sheet = new SheetBuilder(wb, plotData).Build();
            var drawing = sheet.CreateDrawingPatriarch() as XSSFDrawing;
            var anchor = drawing.CreateAnchor(0, 0, 0, 0, 1, 1, 10, 30);
            var chart = drawing.CreateChart(anchor);

            var bottomAxis = chart.CreateCategoryAxis(AxisPosition.Bottom);
            var leftAxis = chart.CreateValueAxis(AxisPosition.Left);

            var barChartData = chart.CreateData<string, double>(ChartTypes.BAR, bottomAxis, leftAxis);

            var xs = XDDFDataSourcesFactory.FromStringCellRange(sheet, CellRangeAddress.ValueOf("A1:J1"));
            var ys = XDDFDataSourcesFactory.FromNumericCellRange(sheet, CellRangeAddress.ValueOf("A2:J2"));
            barChartData.AddSeries(xs, ys);
            
            chart.Plot(barChartData);
            
            ClassicAssert.IsInstanceOf<XSSFChart>(chart);
            XSSFChart xssfChart = (XSSFChart)chart;
            CT_BarChart ctBarChart = xssfChart.GetCTChart().plotArea.barChart.FirstOrDefault();
            ClassicAssert.NotNull(ctBarChart);
            ClassicAssert.AreEqual(ST_BarGrouping.clustered, ctBarChart!.grouping.val);
        }

        // CT_SerTx requires a strRef or a v; an empty <c:tx/> makes Excel discard the whole drawing.
        [Test]
        public void TestSeriesWithoutTitleWritesNoSeriesText()
        {
            using XSSFWorkbook wb = new XSSFWorkbook();
            ISheet sheet = new SheetBuilder(wb, plotData).Build();
            var drawing = (XSSFDrawing)sheet.CreateDrawingPatriarch();
            var chart = (XSSFChart)drawing.CreateChart(drawing.CreateAnchor(0, 0, 0, 0, 1, 1, 10, 30));

            var barChartData = chart.CreateData<string, double>(ChartTypes.BAR,
                chart.CreateCategoryAxis(AxisPosition.Bottom), chart.CreateValueAxis(AxisPosition.Left));
            barChartData.AddSeries(
                XDDFDataSourcesFactory.FromStringCellRange(sheet, CellRangeAddress.ValueOf("A1:J1")),
                XDDFDataSourcesFactory.FromNumericCellRange(sheet, CellRangeAddress.ValueOf("A2:J2")));
            chart.Plot(barChartData);

            using XSSFWorkbook readBack = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            XSSFChart readChart = ((XSSFSheet)readBack.GetSheetAt(0)).GetDrawingPatriarch().GetCharts().Single();
            XmlDocument xml = new XmlDocument();
            using (Stream stream = readChart.GetPackagePart().GetInputStream())
            {
                xml.Load(stream);
            }
            XmlNamespaceManager ns = new XmlNamespaceManager(xml.NameTable);
            ns.AddNamespace("c", "http://schemas.openxmlformats.org/drawingml/2006/chart");
            ClassicAssert.AreEqual(1, xml.SelectNodes("//c:barChart/c:ser", ns).Count);
            ClassicAssert.AreEqual(0, xml.SelectNodes("//c:barChart/c:ser/c:tx", ns).Count);
        }

        // Excel takes the legend key color of a series from c:ser/c:spPr and the color of each column from c:dPt/c:spPr.
        [Test]
        public void TestSeriesAndDataPointColorsAreWrittenInChartNamespace()
        {
            using XSSFWorkbook wb = new XSSFWorkbook();
            ISheet sheet = new SheetBuilder(wb, plotData).Build();
            var drawing = (XSSFDrawing)sheet.CreateDrawingPatriarch();
            var chart = (XSSFChart)drawing.CreateChart(drawing.CreateAnchor(0, 0, 0, 0, 1, 1, 10, 30));
            chart.GetOrAddLegend().Position = LegendPosition.Bottom;

            var barChartData = chart.CreateData<string, double>(ChartTypes.BAR,
                chart.CreateCategoryAxis(AxisPosition.Bottom), chart.CreateValueAxis(AxisPosition.Left));
            var series = barChartData.AddSeries(
                XDDFDataSourcesFactory.FromStringCellRange(sheet, CellRangeAddress.ValueOf("A1:J1")),
                XDDFDataSourcesFactory.FromNumericCellRange(sheet, CellRangeAddress.ValueOf("A2:J2")));

            XDDFShapeProperties seriesFill = new XDDFShapeProperties();
            seriesFill.GetXmlObject().AddNewSolidFill().AddNewSrgbClr().val = new byte[] { 0x36, 0xA2, 0xEB };
            series.SetShapeProperties(seriesFill);

            chart.Plot(barChartData);

            CT_BarSer ctSeries = chart.GetCTChart().plotArea.barChart.Single().ser.Single();
            ctSeries.dPt = new List<CT_DPt>();
            for (uint i = 0; i < 10; i++)
            {
                CT_DPt point = new CT_DPt { idx = new CT_UnsignedInt { val = i } };
                point.spPr = new CT_ShapeProperties();
                point.spPr.AddNewSolidFill().AddNewSrgbClr().val = i % 2 == 0
                    ? new byte[] { 0xFF, 0x63, 0x84 }
                    : new byte[] { 0x73, 0xE6, 0x6C };
                ctSeries.dPt.Add(point);
            }

            using XSSFWorkbook readBack = XSSFTestDataSamples.WriteOutAndReadBack(wb);
            XSSFChart readChart = ((XSSFSheet)readBack.GetSheetAt(0)).GetDrawingPatriarch().GetCharts().Single();
            XmlDocument xml = new XmlDocument();
            using (Stream stream = readChart.GetPackagePart().GetInputStream())
            {
                xml.Load(stream);
            }
            XmlNamespaceManager ns = new XmlNamespaceManager(xml.NameTable);
            ns.AddNamespace("c", "http://schemas.openxmlformats.org/drawingml/2006/chart");
            ns.AddNamespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main");

            XmlNode seriesSpPr = xml.SelectSingleNode("//c:barChart/c:ser/c:spPr", ns);
            ClassicAssert.NotNull(seriesSpPr);
            ClassicAssert.AreEqual("36A2EB", seriesSpPr.SelectSingleNode("a:solidFill/a:srgbClr/@val", ns)?.Value);

            XmlNodeList pointFills = xml.SelectNodes("//c:barChart/c:ser/c:dPt/c:spPr/a:solidFill/a:srgbClr", ns);
            ClassicAssert.AreEqual(10, pointFills.Count);
            ClassicAssert.AreEqual("FF6384", pointFills[0].Attributes["val"].Value);
            ClassicAssert.AreEqual("73E66C", pointFills[1].Attributes["val"].Value);

            ClassicAssert.AreEqual(0, xml.SelectNodes("//*[local-name()='spPr' and namespace-uri()='']").Count);
        }
    }
}
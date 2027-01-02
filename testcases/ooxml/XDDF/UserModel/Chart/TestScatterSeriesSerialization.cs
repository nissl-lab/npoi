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

using System.IO;
using System.Linq;
using System.Xml.Linq;
using NPOI.OpenXmlFormats.Dml.Chart;
using NUnit.Framework;

namespace TestCases.XDDF.UserModel.Chart
{
    [TestFixture]
    public class TestScatterSeriesSerialization
    {
        [Test]
        public void WritesScatterSeriesChildrenInChartNamespaceAndSchemaOrder()
        {
            CT_ChartSpace space = new CT_ChartSpace();
            CT_ScatterSer series = space.AddNewChart().AddNewPlotArea().AddNewScatterChart().AddNewSer();
            series.AddNewIdx();
            series.AddNewOrder();
            series.AddNewSpPr();
            series.AddNewMarker();
            series.dPt = [new CT_DPt { idx = new CT_UnsignedInt() }];
            series.dLbls = new CT_DLbls();
            series.trendline = [new CT_Trendline { trendlineType = new CT_TrendlineType { val = ST_TrendlineType.power } }];
            series.errBars = [new CT_ErrBars()];
            series.AddNewXVal();
            series.AddNewYVal();
            series.AddNewSmooth();

            using MemoryStream output = new MemoryStream();
            space.Save(output);
            using MemoryStream input = new MemoryStream(output.ToArray());
            XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
            XElement ser = XDocument.Load(input).Descendants(c + "ser").Single();
            XName[] expected =
            [
                c + "idx", c + "order", c + "spPr", c + "marker", c + "dPt", c + "dLbls",
                c + "trendline", c + "errBars", c + "xVal", c + "yVal", c + "smooth"
            ];
            Assert.That(ser.Elements().Select(element => element.Name), Is.EqualTo(expected));
        }
    }
}

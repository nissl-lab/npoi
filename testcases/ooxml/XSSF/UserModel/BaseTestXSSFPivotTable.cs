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
namespace TestCases.XSSF.UserModel
{
    using System;
    using System.Collections.Generic;
    using System.IO;
    using System.Xml.Linq;
    using NPOI.OpenXmlFormats.Spreadsheet;
    using NPOI.SS.UserModel;
    using NPOI.SS.Util;
    using NPOI.XSSF;
    using NPOI.XSSF.UserModel;
    using NUnit.Framework;using NUnit.Framework.Legacy;


    public abstract class BaseTestXSSFPivotTable
    {
        private static XSSFITestDataProvider _testDataProvider = XSSFITestDataProvider.instance;
        protected XSSFWorkbook wb;
        protected XSSFPivotTable pivotTable;
        protected XSSFPivotTable offsetPivotTable;
        protected ICell offsetOuterCell;
        public abstract void SetUp();

        [TearDown]
        public void TearDown()
        {
            if (wb != null)
            {
                XSSFWorkbook wb2 = _testDataProvider.WriteOutAndReadBack(wb) as XSSFWorkbook;
                wb.Close();
                wb2.Close();
            }
        }

        /**
         * Verify that when creating a row label it's  Created on the correct row
         * and the count is increased by one.
         */
        [Test]
        public void TestAddRowLabelToPivotTable()
        {
            int columnIndex = 0;

            ClassicAssert.AreEqual(0, pivotTable.GetRowLabelColumns().Count);

            pivotTable.AddRowLabel(columnIndex);
            CT_PivotTableDefinition defintion = pivotTable.GetCTPivotTableDefinition();

            ClassicAssert.AreEqual(defintion.rowFields.GetFieldArray(0).x, columnIndex);
            ClassicAssert.AreEqual(defintion.rowFields.count, 1);
            ClassicAssert.AreEqual(1, pivotTable.GetRowLabelColumns().Count);

            columnIndex = 1;
            pivotTable.AddRowLabel(columnIndex);
            ClassicAssert.AreEqual(2, pivotTable.GetRowLabelColumns().Count);

            ClassicAssert.AreEqual(0, (int)pivotTable.GetRowLabelColumns()[(0)]);
            ClassicAssert.AreEqual(1, (int)pivotTable.GetRowLabelColumns()[(1)]);
        }
        /**
         * Verify that it's not possible to create a row label outside of the referenced area.
         */
        [Test]
        public void TestAddRowLabelOutOfRangeThrowsException()
        {
            ClassicAssert.Throws<IndexOutOfRangeException>(()=>{
                pivotTable.AddRowLabel(5);
            });
        }

        /**
         * Verify that when creating one column label, no col fields are being Created.
         */
        [Test]
        public void TestAddOneColumnLabelToPivotTableDoesNotCreateColField()
        {
            int columnIndex = 0;

            pivotTable.AddColumnLabel(DataConsolidateFunction.SUM, columnIndex);
            CT_PivotTableDefinition defintion = pivotTable.GetCTPivotTableDefinition();

            ClassicAssert.AreEqual(defintion.colFields, null);
        }

        /**
         * Verify that it's possible to create three column labels with different DataConsolidateFunction
         */
        [Test]
        public void TestAddThreeDifferentColumnLabelsToPivotTable()
        {
            int columnOne = 0;
            int columnTwo = 1;
            int columnThree = 2;

            pivotTable.AddColumnLabel(DataConsolidateFunction.SUM, columnOne);
            pivotTable.AddColumnLabel(DataConsolidateFunction.MAX, columnTwo);
            pivotTable.AddColumnLabel(DataConsolidateFunction.MIN, columnThree);
            CT_PivotTableDefinition defintion = pivotTable.GetCTPivotTableDefinition();

            ClassicAssert.AreEqual(defintion.dataFields.dataField.Count, 3);
        }


        /**
         * Verify that it's possible to create three column labels with the same DataConsolidateFunction
         */
        [Test]
        public void TestAddThreeSametColumnLabelsToPivotTable()
        {
            int columnOne = 0;
            int columnTwo = 1;
            int columnThree = 2;

            pivotTable.AddColumnLabel(DataConsolidateFunction.SUM, columnOne);
            pivotTable.AddColumnLabel(DataConsolidateFunction.SUM, columnTwo);
            pivotTable.AddColumnLabel(DataConsolidateFunction.SUM, columnThree);
            CT_PivotTableDefinition defintion = pivotTable.GetCTPivotTableDefinition();

            ClassicAssert.AreEqual(defintion.dataFields.dataField.Count, 3);
        }

        /**
         * Verify that when creating two column labels, a col field is being Created and X is Set to -2.
         */
        [Test]
        public void TestAddTwoColumnLabelsToPivotTable()
        {
            int columnOne = 0;
            int columnTwo = 1;

            pivotTable.AddColumnLabel(DataConsolidateFunction.SUM, columnOne);
            pivotTable.AddColumnLabel(DataConsolidateFunction.SUM, columnTwo);
            CT_PivotTableDefinition defintion = pivotTable.GetCTPivotTableDefinition();

            ClassicAssert.AreEqual(defintion.colFields.field[0].x, -2);
        }

        /**
         * Verify that a data field is Created when creating a data column
         */
        [Test]
        public void TestColumnLabelCreatesDataField()
        {
            int columnIndex = 0;

            pivotTable.AddColumnLabel(DataConsolidateFunction.SUM, columnIndex);

            CT_PivotTableDefinition defintion = pivotTable.GetCTPivotTableDefinition();

            ClassicAssert.AreEqual(defintion.dataFields.dataField[(0)].fld, columnIndex);
            ClassicAssert.AreEqual(defintion.dataFields.dataField[(0)].subtotal,
                    (ST_DataConsolidateFunction)(DataConsolidateFunction.SUM.Value));
        }

        /**
         * Verify that it's possible to Set a custom name when creating a data column
         */
        [Test]
        public void TestColumnLabelSetCustomName()
        {
            int columnIndex = 0;

            String customName = "Custom Name";

            pivotTable.AddColumnLabel(DataConsolidateFunction.SUM, columnIndex, customName);

            CT_PivotTableDefinition defintion = pivotTable.GetCTPivotTableDefinition();

            ClassicAssert.AreEqual(defintion.dataFields.dataField[(0)].fld, columnIndex);
            ClassicAssert.AreEqual(defintion.dataFields.dataField[(0)].name, customName);
        }

        /// <summary>
        /// Verify that it's possible to Set the format to the data column
        /// </summary>
        [Test]
        public void TestColumnLabelSetDataFormat()
        {
            int columnIndex = 0;

            string format = "#,##0.0";
        
            pivotTable.AddColumnLabel(DataConsolidateFunction.SUM, columnIndex, null, format);

            CT_PivotTableDefinition defintion = pivotTable.GetCTPivotTableDefinition();

            ClassicAssert.AreEqual(defintion.dataFields.GetDataFieldArray(0).fld, columnIndex);
            ClassicAssert.AreEqual(defintion.dataFields.GetDataFieldArray(0).numFmtId, wb.CreateDataFormat().GetFormat(format));
        }

        /**
         * Verify that it's not possible to create a column label outside of the referenced area.
         */
        [Test]
        public void TestAddColumnLabelOutOfRangeThrowsException()
        {
            ClassicAssert.Throws<IndexOutOfRangeException>(()=>{
                pivotTable.AddColumnLabel(DataConsolidateFunction.SUM, 5);
            });
        }

        /**
        * Verify when creating a data column Set to a data field, the data field with the corresponding
        * column index will be Set to true.
        */
        [Test]
        public void TestAddDataColumn()
        {
            int columnIndex = 0;
            bool isDataField = true;

            pivotTable.AddDataColumn(columnIndex, isDataField);
            CT_PivotFields pivotFields = pivotTable.GetCTPivotTableDefinition().pivotFields;
            ClassicAssert.AreEqual(pivotFields.GetPivotFieldArray(columnIndex).dataField, isDataField);
        }

        /**
         * Verify that it's not possible to create a data column outside of the referenced area.
         */
        [Test]
        public void TestAddDataColumnOutOfRangeThrowsException()
        {
            ClassicAssert.Throws<IndexOutOfRangeException>(()=>{
                pivotTable.AddDataColumn(5, true);
            });
        }

        /**
        * Verify that it's possible to create a new filter
        */
        [Test]
        public void TestAddReportFilter()
        {
            int columnIndex = 0;

            pivotTable.AddReportFilter(columnIndex);
            CT_PageFields fields = pivotTable.GetCTPivotTableDefinition().pageFields;
            CT_PageField field = fields.pageField[(0)];
            ClassicAssert.AreEqual(field.fld, columnIndex);
            ClassicAssert.AreEqual(field.hier, -1);
            ClassicAssert.AreEqual(fields.count, 1);
        }

        [Test]
        public void TestReportFilterDoesNotInventSharedItemIndexes()
        {
            pivotTable.AddReportFilter(0);

            using XSSFWorkbook saved = (XSSFWorkbook)_testDataProvider.WriteOutAndReadBack(wb);
            XSSFPivotTable table = ((XSSFSheet)saved.GetSheetAt(0)).GetPivotTables()[0];
            using Stream stream = table.GetPackagePart().GetInputStream();
            XElement root = XElement.Load(stream);
            XNamespace ns = root.Name.Namespace;
            XElement field = root.Element(ns + "pivotFields").Element(ns + "pivotField");
            ClassicAssert.AreEqual("axisPage", (string)field.Attribute("axis"));
            XElement items = field.Element(ns + "items");
            ClassicAssert.IsNotEmpty(items.Elements(ns + "item"));
            foreach (XElement item in items.Elements(ns + "item"))
            {
                ClassicAssert.AreEqual("default", (string)item.Attribute("t"));
                ClassicAssert.IsNull(item.Attribute("x"));
            }
        }

        [Test]
        public void TestPivotItemIndexesSurviveRoundTrip()
        {
            pivotTable.AddReportFilter(0);
            List<CT_Item> items = pivotTable.GetCTPivotTableDefinition().pivotFields.pivotField[0].items.item;
            items[0].t = ST_ItemType.data;
            items[1].x = 1;

            using XSSFWorkbook saved = (XSSFWorkbook)_testDataProvider.WriteOutAndReadBack(wb);
            XSSFPivotTable table = ((XSSFSheet)saved.GetSheetAt(0)).GetPivotTables()[0];
            List<CT_Item> savedItems = table.GetCTPivotTableDefinition().pivotFields.pivotField[0].items.item;
            ClassicAssert.IsTrue(savedItems[0].xSpecified);
            ClassicAssert.AreEqual(0, savedItems[0].x);
            ClassicAssert.IsTrue(savedItems[1].xSpecified);
            ClassicAssert.AreEqual(1, savedItems[1].x);
        }

        /**
        * Verify that it's not possible to create a new filter outside of the referenced area.
        */
        [Test]
        public void TestAddReportFilterOutOfRangeThrowsException()
        {
            ClassicAssert.Throws<IndexOutOfRangeException>(()=>{
                pivotTable.AddReportFilter(5);
            });
        }

        /**
         * Verify that the Pivot Table operates only within the referenced area, even when the
         * first column of the referenced area is not index 0.
         */
        [Test]
        public void TestAddDataColumnWithOffsetData()
        {
            offsetPivotTable.AddColumnLabel(DataConsolidateFunction.SUM, 1);
            ClassicAssert.AreEqual(CellType.Numeric, offsetOuterCell.CellType);

            offsetPivotTable.AddColumnLabel(DataConsolidateFunction.SUM, 0);
        }
        private void checkPivotTables(XSSFWorkbook wb)
        {
            IList<XSSFPivotTable> pivotTables = (wb.GetSheetAt(0) as XSSFSheet).GetPivotTables();
            ClassicAssert.IsNotNull(pivotTables);
            ClassicAssert.AreEqual(3, pivotTables.Count);
            XSSFPivotTable pivotTable = pivotTables[0];
            checkPivotTable(pivotTable);
        }
        private void checkPivotTable(XSSFPivotTable pivotTableBack)
        {
            ClassicAssert.IsNotNull(pivotTableBack.GetPivotCacheDefinition());
            ClassicAssert.IsNotNull(pivotTableBack.GetPivotCacheDefinition().GetCTPivotCacheDefinition());
            CT_CacheFields cacheFields = pivotTableBack.GetPivotCacheDefinition().GetCTPivotCacheDefinition().cacheFields;
            ClassicAssert.IsNotNull(cacheFields);
            ClassicAssert.AreEqual(8, cacheFields.SizeOfCacheFieldArray());
            ClassicAssert.AreEqual("A", cacheFields.cacheField[0].name);
        }

        [Test]
        public void TestPivotTableSheetNamesAreCaseInsensitive()
        {
            wb.SetSheetName(0, "original");
            wb.SetSheetName(1, "offset");
            XSSFSheet original = wb.GetSheet("OriginaL") as XSSFSheet;
            XSSFSheet offset = wb.GetSheet("OffseT") as XSSFSheet;
            // assume sheets are accessible via case-insensitive name
            ClassicAssert.IsNotNull(original);
            ClassicAssert.IsNotNull(offset);

            AreaReference source = wb.GetCreationHelper().CreateAreaReference("ORIGinal!A1:C2");
            // create a pivot table on the same sheet, case insensitive
            original.CreatePivotTable(source, new CellReference("W1"));
            // create a pivot table on a different sheet, case insensitive
            offset.CreatePivotTable(source, new CellReference("W1"));
        }

        /// <summary>
        /// Verify that when creating a col label it's  created on the correct column
        /// and the count is increased by one.
        /// </summary>
        [Test]
        public void TestAddColLabelToPivotTable()
        {
            int columnIndex = 0;

            ClassicAssert.AreEqual(0, pivotTable.GetColLabelColumns().Count);
        
            pivotTable.AddColLabel(columnIndex);
            CT_PivotTableDefinition defintion = pivotTable.GetCTPivotTableDefinition();

            ClassicAssert.AreEqual(defintion.colFields.field[0].x, columnIndex);
            ClassicAssert.AreEqual(defintion.colFields.count, 1);
            ClassicAssert.AreEqual(1, pivotTable.GetColLabelColumns().Count);
        
            columnIndex = 1;
            pivotTable.AddColLabel(columnIndex);
            ClassicAssert.AreEqual(2, pivotTable.GetColLabelColumns().Count);
        
            ClassicAssert.AreEqual(0, (int)pivotTable.GetColLabelColumns()[0]);
            ClassicAssert.AreEqual(1, (int)pivotTable.GetColLabelColumns()[1]);
        }

        /// <summary>
        /// Verify that it's not possible to create a col label outside of the referenced area.
        /// </summary>
        [Test]
        public void TestAddColLabelOutOfRangeThrowsException()
        {
            ClassicAssert.Throws<IndexOutOfRangeException>(() => 
                pivotTable.AddColLabel(5));
        }
    }
}

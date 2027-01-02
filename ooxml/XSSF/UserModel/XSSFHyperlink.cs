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
using NPOI.OpenXml4Net.OPC;
using System;
using NPOI.SS.Util;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.Util;

namespace NPOI.XSSF.UserModel
{
    /**
     * XSSF Implementation of a Hyperlink.
     * Note - unlike with HSSF, many kinds of hyperlink
     * are largely stored as relations of the sheet
     */
    public class XSSFHyperlink : IHyperlink
    {
        private readonly HyperlinkType _type;
        private readonly CT_Hyperlink _ctHyperlink; //contains a reference to the cell where the hyperlink is anchored, getRef()
        private String _location; //what the hyperlink refers to
        // Only the parts of _location are kept, not the relationship itself: CellUtil.CopyCell copies
        // a hyperlink with everything it refers to, and a relationship refers to the whole package.
        private String _relTarget; //target of the relationship that was read, null if the address has changed
        private String _relLocation; //location that was read, null if there was none or the address has changed

        /**
         * Create a new XSSFHyperlink. This method is protected to be used only by XSSFCreationHelper
         *
         * @param type - the type of hyperlink to create
         */
        public XSSFHyperlink(HyperlinkType type)
        {
            _type = type;
            _ctHyperlink = new CT_Hyperlink();
        }

        /**
         * Create a XSSFHyperlink amd Initialize it from the supplied CTHyperlink bean and namespace relationship
         *
         * @param ctHyperlink the xml bean Containing xml properties
         * @param hyperlinkRel the relationship in the underlying OPC namespace which stores the actual link's Address
         */
        public XSSFHyperlink(CT_Hyperlink ctHyperlink, PackageRelationship hyperlinkRel)
        {
            _ctHyperlink = ctHyperlink;

            // Figure out the Hyperlink type and destination

            if (hyperlinkRel == null)
            {
                // If it has a location, it's internal
                if (ctHyperlink.location != null)
                {
                    _type = HyperlinkType.Document;
                    _location = ctHyperlink.location;
                }
                else if (ctHyperlink.id != null)
                {
                    throw new InvalidOperationException("The hyperlink for cell "
                            + ctHyperlink.@ref + " references relation "
                            + ctHyperlink.id + ", but that didn't exist!");
                }
                else
                {
                    // hyperlink is internal and is not related to other parts
                    _type = HyperlinkType.Document;
                }
            }
            else
            {
                _relTarget = hyperlinkRel.TargetUri.OriginalString;
                _relLocation = ctHyperlink.location;
                _location = _relTarget;
                if (_relLocation != null)
                {
                    // URI fragment
                    _location += "#" + _relLocation;
                }

                // Try to figure out the type
                if (_location.StartsWith("http://") || _location.StartsWith("https://")
                     || _location.StartsWith("ftp://"))
                {
                    _type = HyperlinkType.Url;
                }
                else if (_location.StartsWith("mailto:"))
                {
                    _type = HyperlinkType.Email;
                }
                else
                {
                    _type = HyperlinkType.File;
                }
            }
        }

        /**
         * Create a new XSSFHyperlink. This method is for Internal use only.
         * XSSFHyperlinks can be created by XSSFCreationHelper.
         *
         * @param type - the type of hyperlink to create, see {@link Hyperlink}
         */
        //FIXME: change to protected if/when SXSSFHyperlink class is created
        public XSSFHyperlink(IHyperlink other)
        {
            if (other is XSSFHyperlink xlink)
            {
                _type = xlink.Type;
                _location = xlink._location;
                _relTarget = xlink._relTarget;
                _relLocation = xlink._relLocation;
                _ctHyperlink = xlink._ctHyperlink.Copy();
            }
            else
            {
                _type = other.Type;
                _location = other.Address;
                _ctHyperlink = new CT_Hyperlink();
                SetCellReference(new CellReference(other.FirstRow, other.FirstColumn));
            }
        }

        /**
         * @return the underlying CTHyperlink object
         */
        public CT_Hyperlink GetCTHyperlink()
        {
            return _ctHyperlink;
        }

        /**
         * Do we need to a relation too, to represent
         * this hyperlink?
         */
        public bool NeedsRelationToo()
        {
            return (_type != HyperlinkType.Document);
        }

        /**
         * Generates the relation if required, which is the case if the address has changed
         * or if this hyperlink was in another sheet before
         */
        internal void GenerateRelationIfNeeded(PackagePart sheetPart)
        {
            if (!NeedsRelationToo())
            {
                return;
            }

            String target = _relTarget ?? _location;
            PackageRelationship rel = null;
            if (_ctHyperlink.id != null && sheetPart.HasRelationships)
            {
                rel = sheetPart.GetRelationship(_ctHyperlink.id);
            }
            if (rel == null || rel.TargetUri.OriginalString != target
                || rel.RelationshipType != XSSFRelation.SHEET_HYPERLINKS.Relation)
            {
                // Generate the relation
                rel = sheetPart.AddExternalRelationship(target, XSSFRelation.SHEET_HYPERLINKS.Relation);

                // Update the r:id
                _ctHyperlink.id = rel.Id;
            }
        }

        /**
         * Return the type of this hyperlink
         *
         * @return the type of this hyperlink
         */
        public HyperlinkType Type
        {
            get
            {
                return _type;
            }
        }
        [Obsolete("use property CellRef")]
        public string GetCellRef()
        {
            return _ctHyperlink.@ref;
        }
        /**
         * Get the reference of the cell this applies to,
         * es A55
         */
        public String CellRef
        {
            get
            {
                return _ctHyperlink.@ref;
            }
        }

        /**
         * Hyperlink Address. Depending on the hyperlink type it can be URL, e-mail, path to a file
         *
         * @return the Address of this hyperlink
         */
        public String Address
        {
            get
            {
                return _location;
            }
            set
            {
                Validate(value);
                if (value != _location)
                {
                    if (_relLocation != null && _relLocation == this.Location)
                    {
                        // it is the fragment of the old address, unlike a location that was set later
                        this.Location = null;
                    }
                    _relTarget = null;
                    _relLocation = null;
                }
                _location = value;
                //we must Set location for internal hyperlinks
                if (_type == HyperlinkType.Document)
                {
                    this.Location = value;
                }
            }
        }

        private void Validate(String address)
        {
            switch (_type)
            {
                // email, path to file and url must be valid URIs
                case HyperlinkType.Email:
                case HyperlinkType.File:
                case HyperlinkType.Url:
                    if (!Uri.TryCreate(address, UriKind.RelativeOrAbsolute, out Uri uri))
                        throw new ArgumentException("Address of hyperlink must be a valid URI:" + address);
                    break;
                case HyperlinkType.Document:
                    // currently not evaluating anything.
                    break;
                default:
                    // this check wouldn't need to be done if _type was checked when object was set
                    // since _type is final, this check would only need to be done once
                    throw new InvalidOperationException("Invalid Hyperlink type: " + _type);
            }
        }

        /**
         * Return text label for this hyperlink
         *
         * @return text to display
         */
        public String Label
        {
            get
            {
                return _ctHyperlink.display;
            }
            set
            {
                _ctHyperlink.display = value;
            }
        }

        /**
         * Location within target. If target is a workbook (or this workbook) this shall refer to a
         * sheet and cell or a defined name. Can also be an HTML anchor if target is HTML file.
         *
         * @return location
         */
        public String Location
        {
            get
            {
                return _ctHyperlink.location;
            }

            set
            {
                _ctHyperlink.location = value;
            }
        }


        /**
         * Assigns this hyperlink to the given cell reference
         */
        public void SetCellReference(String ref1)
        {
            _ctHyperlink.@ref = ref1;
        }

        public void SetCellReference(CellReference ref1)
        {
            SetCellReference(ref1.FormatAsString());
        }


        private CellReference buildCellReference()
        {
            String ref1 = _ctHyperlink.@ref;
            if (ref1 == null)
            {
                ref1 = "A1";
            }
            return new CellReference(ref1);
        }


        /**
         * Return the column of the first cell that Contains the hyperlink
         *
         * @return the 0-based column of the first cell that Contains the hyperlink
         */
        public int FirstColumn
        {
            get
            {
                return buildCellReference().Col;
            }
            set
            {
                SetCellReference(new CellReference(FirstRow, value));
            }
        }


        /**
         * Return the column of the last cell that Contains the hyperlink
         * For XSSF, a Hyperlink may only reference one cell
         * 
         * @return the 0-based column of the last cell that Contains the hyperlink
         */
        public int LastColumn
        {
            get
            {
                return buildCellReference().Col;
            }
            set
            {
                this.FirstColumn = value;
            }
        }

        /**
         * Return the row of the first cell that Contains the hyperlink
         *
         * @return the 0-based row of the cell that Contains the hyperlink
         */
        public int FirstRow
        {
            get
            {
                return buildCellReference().Row;
            }
            set
            {
                SetCellReference(new CellReference(value, FirstColumn));
            }
        }


        /**
         * Return the row of the last cell that Contains the hyperlink
         * For XSSF, a Hyperlink may only reference one cell
         *
         * @return the 0-based row of the last cell that Contains the hyperlink
         */
        public int LastRow
        {
            get
            {
                return buildCellReference().Row;
            }
            set
            {
                this.FirstRow = value;
            }
        }

        public string TextMark
        {
            get
            { throw new NotImplementedException(); }
            set
            { throw new NotImplementedException(); }
        }
        /// <summary>
        /// get or set additional text to help the user understand more about the hyperlink
        /// </summary>
        public String Tooltip
        {
            get
            {
                return _ctHyperlink.tooltip;
            }
            set
            {
                _ctHyperlink.tooltip = (value);
            }
        }

    }

}

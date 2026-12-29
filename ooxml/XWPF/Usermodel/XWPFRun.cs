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
namespace NPOI.XWPF.UserModel
{
    using Cysharp.Text;
    using EnumsNET;
    using NPOI.OpenXmlFormats.Dml;
    using NPOI.OpenXmlFormats.Dml.Chart;
    using NPOI.OpenXmlFormats.Dml.WordProcessing;
    using NPOI.OpenXmlFormats.Wordprocessing;
    using NPOI.Util;
    using NPOI.WP.UserModel;
    using System;
    using System.Collections.Generic;
    using System.IO;
    using System.Linq;
    using System.Text; 
    using System.Xml;
    using System.Xml.Linq;
    using System.Xml.Serialization;

    /**
     * @see <a href="http://msdn.microsoft.com/en-us/library/ff533743(v=office.12).aspx">[MS-OI29500] Run Fonts</a> 
     */
    public enum FontCharRange
    {
        None,
        Ascii /* char 0-127 */,
        CS /* complex symbol */,
        EastAsia /* east asia */,
        HAnsi /* high ansi */
    };
    /**
     * XWPFrun.object defines a region of text with a common Set of properties
     *
     * @author Yegor Kozlov
     * @author Gregg Morris (gregg dot morris at gmail dot com) - added getColor(), setColor()
     */
    public class XWPFRun : ISDTContents, IRunElement, ICharacterRun
    {
        private CT_R run;
        private String pictureText;
        //private XWPFParagraph paragraph;
        private IRunBody parent;
        private List<XWPFPicture> pictures;
        private List<XWPFChart> charts;

        /**
         * @param r the CT_R bean which holds the run.attributes
         * @param p the parent paragraph
         */
        public XWPFRun(CT_R r, IRunBody p)
        {
            this.run = r;
            this.parent = p;

            /**
             * reserve already occupied Drawing ids, so reserving new ids later will
             * not corrupt the document
             */
            IList<CT_Drawing> drawingList = r.GetDrawingList();
            foreach(CT_Drawing ctDrawing in drawingList)
            {
                List<CT_Anchor> anchorList = ctDrawing.GetAnchorList();
                foreach(CT_Anchor anchor in anchorList)
                {
                    if(anchor.docPr != null)
                    {
                        this.Document.DrawingIdManager.Reserve(anchor.docPr.id);
                    }
                }
                List<CT_Inline> inlineList = ctDrawing.GetInlineList();
                foreach(CT_Inline inline in inlineList)
                {
                    if(inline.docPr != null)
                    {
                        this.Document.DrawingIdManager.Reserve(inline.docPr.id);
                    }
                }
            }

            //// Look for any text in any of our pictures or Drawings
            using var text = ZString.CreateStringBuilder();
            List<object> pictTextObjs = new List<object>();
            foreach(CT_Picture pic in r.GetPictList())
            {
                pictTextObjs.Add(pic);
            }
            foreach(CT_Drawing draw in drawingList)
            {
                pictTextObjs.Add(draw);
            }
            //foreach (object o in pictTextObjs)
            //{
            //todo:: imlement this
            //XmlObject[] t = o.SelectPath("declare namespace w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' .//w:t");
            //for (int m = 0; m < t.Length; m++)
            //{
            //    NodeList kids = t[m].DomNode.ChildNodes;
            //    for (int n = 0; n < kids.Length; n++)
            //    {
            //        if (kids.Item(n) is Text)
            //        {
            //            if (text.Length > 0)
            //                text.Append("\n");
            //            text.Append(kids.Item(n).NodeValue);
            //        }
            //    }
            //}
            //}
            pictureText = text.ToString();

            // Do we have any embedded pictures?
            // (They're a different CT_Picture, under the Drawingml namespace)
            pictures = new List<XWPFPicture>();
            charts = new List<XWPFChart>();
            foreach(object o in pictTextObjs)
            {
                List<OpenXmlFormats.Dml.Picture.CT_Picture> ctPics = new List<OpenXmlFormats.Dml.Picture.CT_Picture>();
                List<CT_RelId> chartRels = new List<CT_RelId>();
                HandleCTPicturesAndCharts(o, ctPics, chartRels);
                foreach(var pict in ctPics)
                {
                    XWPFPicture picture = new XWPFPicture(pict, this);
                    pictures.Add(picture);
                }
                foreach(var chartRel in chartRels)
                {
                    POIXMLDocumentPart chart = Document.GetRelationById(chartRel.id);
                    if(chart is XWPFChart)
                    {
                        charts.Add((XWPFChart) chart);
                    }
                }
            }   
        

        }

        /**
         * @deprecated Use {@link XWPFRun#XWPFRun(CTR, IRunBody)}
         */
        [Obsolete("Use XWPFRun(CTR, IRunBody)")]
        public XWPFRun(CT_R r, XWPFParagraph p)
            : this(r, (IRunBody) p)
        {
        }

        private static void HandleCTPicturesAndCharts(object o, List<NPOI.OpenXmlFormats.Dml.Picture.CT_Picture> pictures, List<CT_RelId> chartsRels )
        {
            if(o is CT_Drawing drawing)
            {
                if(drawing.inline != null)
                {
                    foreach(CT_Inline inline in drawing.inline)
                    {
                        HandlePicturesAndCharts(inline.graphic.graphicData, pictures, chartsRels);
                    }
                }
            }
            else if(o is CT_GraphicalObjectData data)
            {
                HandlePicturesAndCharts(data, pictures, chartsRels);
            }
        }

        private static void HandlePicturesAndCharts(CT_GraphicalObjectData god, List<NPOI.OpenXmlFormats.Dml.Picture.CT_Picture> pictures, List<CT_RelId> chartsRels)
        {
            foreach(string el in god.Any)
            {
                using var reader = XmlReader.Create(new StringReader(el));
                if(!reader.Read())
                    return;
                if(reader.LocalName=="pic")
                {
                    reader.Close();
                    //only picture will use XmlDocument
                    XmlDocument xmlDoc = new XmlDocument();
                    xmlDoc.LoadXml(el);
                    var node = xmlDoc.DocumentElement;
                    var pict = NPOI.OpenXmlFormats.Dml.Picture.CT_Picture.Parse(node, POIXMLDocumentPart.NamespaceManager);
                    pictures.Add(pict);
                }
                else if(reader.LocalName=="chart")
                {
                    var rel = CT_RelId.Parse(reader);
                    chartsRels.Add(rel);
                    reader.Close();
                }
            }
        }

        /**
         * Get the currently used CT_R object
         * @return CT_R object
         */

        public CT_R GetCTR()
        {
            return run;
        }

        /**
         * Get the currently referenced paragraph/SDT object
         * @return current parent
         */
        public IRunBody Parent
        {
            get
            {
                return parent;
            }
        }
        /**
         * Get the currently referenced paragraph, or null if a SDT object
         * @deprecated use {@link XWPFRun#getParent()} instead
         */
        public XWPFParagraph Paragraph
        {
            get
            {
                if(parent is XWPFParagraph paragraph)
                    return paragraph;
                return null;
            }
        }

        /**
         * @return The {@link XWPFDocument} instance, this run.belongs to, or
         *         <code>null</code> if parent structure (paragraph > document) is not properly Set.
         */
        public XWPFDocument Document
        {
            get
            {
                if(parent != null)
                {
                    return parent.Document;
                }
                return null;
            }
        }

        /**
         * For isBold, isItalic etc
         */
        private static bool IsCTOnOff(CT_OnOff onoff)
        {
            if(!onoff.IsSetVal())
                return true;
            //CT_OnOff.val is a boolean field, and parse "1","-1","true","on" valus as true.
            //see CT_OnOff.Parse(XmlNode, XmlNamespaceManager)
            return onoff.val;
        }

        /**
         * Whether the bold property shall be applied to all non-complex script
         * characters in the contents of this run.when displayed in a document. 
         * <p>
         * This formatting property is a toggle property, which specifies that its
         * behavior differs between its use within a style defInition and its use as
         * direct formatting. When used as part of a style defInition, Setting this
         * property shall toggle the current state of that property as specified up
         * to this point in the hierarchy (i.e. applied to not applied, and vice
         * versa). Setting it to <code>false</code> (or an equivalent) shall
         * result in the current Setting remaining unChanged. However, when used as
         * direct formatting, Setting this property to true or false shall Set the
         * absolute state of the resulting property.
         * </p>
         * <p>
         * If this element is not present, the default value is to leave the
         * formatting applied at previous level in the style hierarchy. If this
         * element is never applied in the style hierarchy, then bold shall not be
         * applied to non-complex script characters.
         * </p>
         *
         * @param value <code>true</code> if the bold property is applied to
         *              this run
         */
        public bool IsBold
        {
            get
            {
                CT_RPr pr = GetRunProperties(false);
                if(pr == null || !pr.IsSetB())
                {
                    return false;
                }
                return IsCTOnOff(pr.b);
            }
            set
            {
                CT_RPr pr = GetRunProperties(true);
                CT_OnOff bold = pr.IsSetB() ? pr.b : pr.AddNewB();
                bold.val = value;
            }
        }

        /**
     * Get text color. The returned value is a string in the hex form "RRGGBB".
     */
        public String GetColor()
        {
            String color = null;
            if(run.IsSetRPr())
            {
                CT_RPr pr = GetRunProperties(false);
                if(pr!=null&&pr.IsSetColor())
                {
                    NPOI.OpenXmlFormats.Wordprocessing.CT_Color clr = pr.color;
                    color = clr.val; //clr.xgetVal().getStringValue();
                }
            }
            return color;
        }

        /**
         * Set text color.
         * @param rgbStr - the desired color, in the hex form "RRGGBB".
         */
        public void SetColor(String rgbStr)
        {
            CT_RPr pr = GetRunProperties(true);
            NPOI.OpenXmlFormats.Wordprocessing.CT_Color color = pr.IsSetColor() ? pr.color : pr.AddNewColor();
            color.val = (rgbStr);
        }
        /**
         * Return the string content of this text run
         *
         * @return the text of this text run.or <code>null</code> if not Set
         */
        public String GetText(int pos)
        {
            return run.SizeOfTArray() == 0 ? null : run.GetTArray(pos).Value;
        }

        /**
         * Returns text embedded in pictures
         */
        public String PictureText
        {
            get
            {
                return pictureText;
            }
        }
        public void ReplaceText(string oldText, string newText)
        {
            if(string.IsNullOrEmpty(oldText))
                throw new ArgumentException("oldText should not be null or empty", nameof(oldText));
            string text = this.Text;
            var matches = new List<int>();
            for(int i = text.IndexOf(oldText, StringComparison.Ordinal); i >= 0;
                i = text.IndexOf(oldText, i + oldText.Length, StringComparison.Ordinal))
                matches.Add(i);
            // from the end, so that the earlier positions stay valid
            for(int i = matches.Count - 1; i >= 0; i--)
                Splice(matches[i], oldText.Length, newText);
        }

        private static readonly char[] ElementChars = { '\t', '\n', '\u2011' };

        /// <summary>
        /// Replaces length characters of <see cref="Text"/> at start, changing only the elements in
        /// that range. Tabs, breaks and non-breaking hyphens found in both the old and the new text,
        /// in the same order, stay as they are.
        /// </summary>
        internal void Splice(int start, int length, string value)
        {
            value = value ?? "";
            string old = Text.Substring(start, length);
            string[] oldParts = old.Split(ElementChars);
            string[] parts = value.Split(ElementChars);
            if(oldParts.Length > 1 && old.Where(c => ElementChars.Contains(c))
                .SequenceEqual(value.Where(c => ElementChars.Contains(c))))
            {
                int end = start + length;
                for(int i = parts.Length - 1; i >= 0; i--)
                {
                    int partStart = end - oldParts[i].Length;
                    if(parts[i] != oldParts[i])
                        SpliceElements(partStart, oldParts[i].Length, parts[i]);
                    end = partStart - 1;
                }
                return;
            }
            SpliceElements(start, length, value);
        }

        /// <summary>
        /// Position in <see cref="Text"/> where each element starts, followed by the length of the text
        /// </summary>
        private int[] ElementOffsets(StringBuilder buffer)
        {
            var offsets = new int[run.Items.Count + 1];
            for(int i = 0; i < run.Items.Count; i++)
            {
                if(run.Items[i] is CT_Ruby ruby)
                    HandleRuby(ruby, buffer, false, false);
                else
                    _getText(run.Items[i], buffer, run.ItemsElementName[i], false);
                offsets[i + 1] = buffer.Length;
            }
            return offsets;
        }

        /// <summary>
        /// Whether that range of <see cref="Text"/> has characters of a w:t, not only of w:delText etc.
        /// </summary>
        internal bool HasTextElement(int start, int length)
        {
            int[] offsets = ElementOffsets(new StringBuilder());
            return Enumerable.Range(0, run.Items.Count).Any(i => run.ItemsElementName[i] == RunItemsChoiceType.t
                && offsets[i + 1] > offsets[i] && offsets[i] < start + length && offsets[i + 1] > start);
        }

        private void SpliceElements(int start, int length, string value)
        {
            var buffer = new StringBuilder();
            int[] offsets = ElementOffsets(buffer);

            var texts = new List<int>();
            var elements = new List<int>();
            for(int i = 0; i < run.Items.Count; i++)
            {
                RunItemsChoiceType name = run.ItemsElementName[i];
                bool isText = run.Items[i] is CT_Text
                    && name != RunItemsChoiceType.instrText && name != RunItemsChoiceType.delInstrText;
                // an element without text (field code, soft hyphen, ...) is never part of the range
                bool overlaps = offsets[i + 1] > offsets[i]
                    && offsets[i] < start + length && offsets[i + 1] > start;
                if(isText && (length > 0 ? overlaps : offsets[i] <= start && start <= offsets[i + 1]))
                    texts.Add(i);
                else if(overlaps)
                {
                    if(!(run.Items[i] is CT_Br || run.Items[i] is CT_PTab
                        || name == RunItemsChoiceType.tab || name == RunItemsChoiceType.cr
                        || name == RunItemsChoiceType.noBreakHyphen))
                    {
                        // ruby, footnote reference, ...: cannot be cut, so write to the first w:t
                        SetText(buffer.ToString().Remove(start, length).Insert(start, value));
                        return;
                    }
                    elements.Add(i);
                }
            }

            // new text goes to a w:t if the range has one, rather than to deleted text
            int target = texts.Count == 0 ? -1
                : texts.Where(i => run.ItemsElementName[i] == RunItemsChoiceType.t).DefaultIfEmpty(texts[0]).First();
            foreach(int i in texts)
            {
                var t = (CT_Text) run.Items[i];
                string content = t.Value ?? "";
                int from = Math.Max(start - offsets[i], 0);
                int to = Math.Min(start + length - offsets[i], content.Length);
                t.Value = content.Substring(0, from) + (i == target ? value : "") + content.Substring(to);
                preserveSpaces(t);
            }

            for(int k = elements.Count - 1; k >= 0; k--)
            {
                run.Items.RemoveAt(elements[k]);
                run.ItemsElementName.RemoveAt(elements[k]);
            }

            if(texts.Count == 0 && value.Length > 0)
            {
                // no w:t in the range, so add one where the range began
                int at = elements.Count > 0 ? elements[0] : Array.FindIndex(offsets, o => o >= start);
                var t = new CT_Text { Value = value };
                preserveSpaces(t);
                run.Items.Insert(at, t);
                run.ItemsElementName.Insert(at, RunItemsChoiceType.t);
            }
        }
        /// <summary>
        ///Sets the text of this text run
        /// </summary>
        /// <param name="value">the literal text which shall be displayed in the document</param>
        public void SetText(String value)
        {
            SetText(value, 0);
        }


        public void AppendText(String value)
        {
            SetText(value, run.GetTList().Count);
        }

        /// <summary>
        /// Sets the text of this text run.in the 
        /// </summary>
        /// <param name="value">the literal text which shall be displayed in the document</param>
        /// <param name="pos">position in the text array (NB: 0 based)</param>
        public void SetText(String value, int pos)
        {
            int length = run.SizeOfTArray();
            if(pos > length)
                throw new IndexOutOfRangeException("Value too large for the parameter position");
            CT_Text t = (pos < length && pos >= 0) ? run.GetTArray(pos): run.AddNewT();
            t.Value = (value);
            preserveSpaces(t);
        }

        /**
         * Whether the italic property should be applied to all non-complex script
         * characters in the contents of this run.when displayed in a document.
         *
         * @return <code>true</code> if the italic property is applied
         */
        public bool IsItalic
        {
            get
            {
                CT_RPr pr = GetRunProperties(false);
                if(pr == null || !pr.IsSetI())
                    return false;
                return IsCTOnOff(pr.i);
            }
            set
            {
                CT_RPr pr = GetRunProperties(true);
                CT_OnOff italic = pr.IsSetI() ? pr.i : pr.AddNewI();
                italic.val = value;
            }
        }


        /**
         * Specifies that the contents of this run.should be displayed along with an
         * underline appearing directly below the character heigh
         *
         * @return the Underline pattern Applyed to this run
         * @see UnderlinePatterns
         */
        public UnderlinePatterns Underline
        {
            get
            {
                var value = UnderlinePatterns.None;
                CT_Underline underline = GetCTUnderline(false);
                if(underline != null)
                {
                    ST_Underline baseValue = underline.val;
                    value = EnumConverter.ValueOf<UnderlinePatterns, ST_Underline>(baseValue);
                }
                return value;
            }
            set
            {
                CT_Underline underline = GetCTUnderline(true);
                underline.val = EnumConverter.ValueOf<ST_Underline, UnderlinePatterns>(value);
            }
        }
        /**
     * Get the CTUnderline for the run.
     * @param create Create a new underline if necessary
     * @return The underline, or null create is false and there is no underline.
     */
        private CT_Underline GetCTUnderline(bool create)
        {
            CT_RPr pr = GetRunProperties(true);
            CT_Underline underline = pr.u;
            if(create && underline == null)
            {
                underline = pr.AddNewU();
            }
            return underline;
        }

        internal void InsertText(CT_Text text, int textIndex)
        {
            run.GetTList().Insert(textIndex, text);
        }

        /// <summary>
        /// insert text at start index in the run
        /// </summary>
        /// <param name="text">insert text</param>
        /// <param name="startIndex">start index of the insertion in the run text</param>
        public void InsertText(string text, int startIndex)
        {
            IList<CT_Text> texts = run.GetTList();
            int endPos = 0;
            int startPos = 0;
            for(int i = 0; i < texts.Count; i++)
            {
                startPos = endPos;
                endPos += texts[i].Value.Length;
                if(endPos > startIndex)
                {
                    texts[i].Value = texts[i].Value.Insert(startIndex - startPos, text);
                    break;
                }
            }
        }

        /// <summary>
        /// Returns number of text element
        /// </summary>
        public int NumberOfTexts
        {
            get { return run.SizeOfTArray(); }
        }

        /// <summary>
        /// Returns the text as stored in the document. Unlike <see cref="ToString"/> and
        /// <see cref="GetText()"/>, caps and small caps formatting does not change it.
        /// </summary>
        public string Text
        {
            get
            {
                var text = new StringBuilder();
                HandleRun(run, text, false);
                return text.ToString();
            }
        }

        /// <summary>
        /// Returns the string version of the text and the phonetic string,
        /// in upper case where the caps or small caps formatting is set
        /// </summary>
        public override string ToString()
        {
            string phonetic = GetPhonetic();
            var text = new StringBuilder();
            if(phonetic.Length > 0)
            {
                HandleRun(run, text, true);
                text.Append(" ("+phonetic+")");
            }
            else
            {
                HandleRun(run, text, true);
            }
            // Any picture text?
            if(pictureText != null && pictureText.Length > 0)
            {
                text.Append("\n");
                text.Append(pictureText);
            }
            return text.ToString();
        }
        /// <summary>
        /// Returns the string version of the text without the phonetic string,
        /// in upper case where the caps or small caps formatting is set
        /// </summary>
        public string GetText()
        {
            var text = new StringBuilder();
            HandleRun(run, text, true);
            return text.ToString();
        }
        /// <summary>
        /// Returns the string version of the text, with tabs and
        /// carriage returns in place of their xml equivalents.
        /// </summary>
        private void HandleRun(CT_R run, StringBuilder text, bool applyCaps)
        {
            bool upperCase = applyCaps && HasCapsFormatting(run);

            // Grab the text and tabs of the text run
            // Do so in a way that preserves the ordering

            for(int i = 0; i < run.Items.Count; i++)
            {
                object o = run.Items[i];
                if(o is CT_Ruby)
                {
                    HandleRuby(o as CT_Ruby, text, false, applyCaps);
                    continue;
                }
                _getText(o, text, run.ItemsElementName[i], upperCase);
            }

        }

        /// <summary>
        /// </summary>
        /// <returns>the phonetic (ruby) string associated with this run or an empty string if none exists</returns>
        public string GetPhonetic()
        {
            var text = new StringBuilder();

            // Grab the text and tabs of the text run
            // Do so in a way that preserves the ordering
            for(int i = 0; i < run.Items.Count; i++)
            {
                object o = run.Items[i];
                if(o is CT_Ruby)
                {
                    HandleRuby(o as CT_Ruby, text, true, true);
                }
            }
            // Any picture text?
            if(pictureText != null && pictureText.Length > 0)
            {
                text.Append("\n");
                text.Append(pictureText);
                text.Append("\n");
            }

            return text.ToString();
        }

        /// <summary>
        /// </summary>
        /// <param name="rubyObj">rubyobject</param>
        /// <param name="text">buffer to which to append the content</param>
        /// <param name="extractPhonetic">extract the phonetic (rt) component or the base component</param>
        /// <param name="applyCaps">return text with caps or small caps formatting in upper case</param>
        private void HandleRuby(CT_Ruby rubyObj, StringBuilder text,
            bool extractPhonetic, bool applyCaps)
        {
            //according to the spec, a ruby object
            //has the phonetic (rt) first, then the actual text (base)
            //second.
            if(extractPhonetic && rubyObj.rt!=null)
            {
                handleRubyContent(rubyObj.rt, text, applyCaps);
            }
            if(!extractPhonetic && rubyObj.rubyBase!=null)
            {
                handleRubyContent(rubyObj.rubyBase, text, applyCaps);
            }
        }

        private void handleRubyContent(CT_RubyContent rbc, StringBuilder text, bool applyCaps)
        {
            for(int i = 0; i<rbc.Items.Count; i++)
            {
                if(rbc.ItemsElementName[i] == ItemsChoiceType16.r)
                {
                    HandleRun(rbc.Items[i] as CT_R, text, applyCaps);
                }
                else if(rbc.ItemsElementName[i] == ItemsChoiceType16.oMath)
                {
                    HandleOMath((OpenXmlFormats.Shared.CT_OMath) rbc.Items[i], text, applyCaps);

                }
                else if(rbc.ItemsElementName[i] == ItemsChoiceType16.oMathPara)
                {
                    OpenXmlFormats.Shared.CT_OMathPara oMathPara = (OpenXmlFormats.Shared.CT_OMathPara)rbc.Items[i];
                    for(int j = 0; j<oMathPara.oMath.Count; j++)
                    {
                        HandleOMath(oMathPara.oMath[j], text, applyCaps);
                    }
                }
                else if(rbc.Items[i] is CT_RunTrackChange rtc)
                {
                    for(int j = 0; j<rbc.Items.Count; j++)
                    {
                        if(rbc.ItemsElementName[j] == ItemsChoiceType16.r)
                        {
                            HandleRun(rbc.Items[j] as CT_R, text, applyCaps);
                        }
                    }
                }
            }
        }

        private void HandleOMath(OpenXmlFormats.Shared.CT_OMath oMath, StringBuilder text, bool applyCaps)
        {
            for(var j = 0; j < oMath.Items.Count; j++)
            {
                if(oMath.ItemsElementName[j] == OpenXmlFormats.Shared.ItemsChoiceType8.r)
                {
                    HandleRun(oMath.Items[j] as CT_R, text, applyCaps);
                }
            }
        }

        private static bool HasCapsFormatting(CT_R run)
        {
            CT_RPr pr = run.rPr;
            return pr != null
                && ((pr.IsSetCaps() && IsCTOnOff(pr.caps)) || (pr.IsSetSmallCaps() && IsCTOnOff(pr.smallCaps)));
        }

        private static void _getText(object o, StringBuilder text, RunItemsChoiceType itemType, bool upperCase)
        {
            if(o is CT_Text ctText)
            {
                // Field Codes (w:instrText and w:delInstrText, defined in spec sec. 17.16.23)
                //  come up as instances of CTText, but we don't want them
                //  in the normal text output
                if(itemType != RunItemsChoiceType.instrText && itemType != RunItemsChoiceType.delInstrText)
                {
                    text.Append(upperCase ? ctText.Value?.ToUpper(LocaleUtil.GetUserLocale()) : ctText.Value);
                }
            }

            // Complex type evaluation (currently only for extraction of check boxes)
            if(o is CT_FldChar ctfldChar)
            {
                if(ctfldChar.fldCharType == ST_FldCharType.begin)
                {
                    if(ctfldChar.ffData != null)
                    {
                        foreach(CT_FFCheckBox checkBox in ctfldChar.ffData.GetCheckBoxList())
                        {
                            if(checkBox.@default != null && checkBox.@default.val == true)
                            {
                                text.Append("|X|");
                            }
                            else
                            {
                                text.Append("|_|");
                            }
                        }
                    }
                }
            }

            if(o is CT_PTab)
            {
                text.Append("\t");
            }
            if(o is CT_Br)
            {
                text.Append("\n");
            }
            if(o is CT_Empty)
            {
                // Some inline text elements Get returned not as
                //  themselves, but as CTEmpty, owing to some odd
                //  definitions around line 5642 of the XSDs
                // This bit works around it, and replicates the above
                //  rules for that case
                if(itemType == RunItemsChoiceType.tab)
                {
                    text.Append("\t");
                }
                if(itemType == RunItemsChoiceType.br)
                {
                    text.Append("\n");
                }
                if(itemType == RunItemsChoiceType.cr)
                {
                    text.Append("\n");
                }
                if(itemType == RunItemsChoiceType.noBreakHyphen)
                {
                    // U+2011 NON-BREAKING HYPHEN
                    text.Append('\u2011');
                }
            }
            if(o is CT_FtnEdnRef ftn)
            {
                string footnoteRef = ftn.DomNode.LocalName.Equals("footnoteReference") ?
                        "[footnoteRef:" + ftn.id + "]" : "[endnoteRef:" + ftn.id + "]";
                text.Append(footnoteRef);
            }
        }
        /**
         * Specifies that the contents of this run.shall be displayed with a single
         * horizontal line through the center of the line.
         *
         * @return <code>true</code> if the strike property is applied
         */
        public bool IsStrikeThrough
        {
            get
            {
                CT_RPr pr = run.rPr;
                if(pr == null || !pr.IsSetStrike())
                    return false;
                return IsCTOnOff(pr.strike);
            }
            set
            {
                CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
                CT_OnOff strike = pr.IsSetStrike() ? pr.strike : pr.AddNewStrike();
                strike.val = value;//(value ? ST_OnOff.True : ST_OnOff.False);
            }
        }
        /**
         * Specifies that the contents of this run.shall be displayed with a single
         * horizontal line through the center of the line.
         * <p>
         * This formatting property is a toggle property, which specifies that its
         * behavior differs between its use within a style defInition and its use as
         * direct formatting. When used as part of a style defInition, Setting this
         * property shall toggle the current state of that property as specified up
         * to this point in the hierarchy (i.e. applied to not applied, and vice
         * versa). Setting it to false (or an equivalent) shall result in the
         * current Setting remaining unChanged. However, when used as direct
         * formatting, Setting this property to true or false shall Set the absolute
         * state of the resulting property.
         * </p>
         * <p>
         * If this element is not present, the default value is to leave the
         * formatting applied at previous level in the style hierarchy. If this
         * element is never applied in the style hierarchy, then strikethrough shall
         * not be applied to the contents of this run.
         * </p>
         *
         * @param value <code>true</code> if the strike property is applied to
         *              this run
         */
        [Obsolete]
        public bool IsStrike
        {
            get
            {
                return IsStrikeThrough;
            }
            set
            {
                IsStrikeThrough = value;
            }
        }
        /**
         * Specifies that the contents of this run shall be displayed with a double
         * horizontal line through the center of the line.
         *
         * @return <code>true</code> if the double strike property is applied
         */
        public bool IsDoubleStrikeThrough
        {
            get
            {
                CT_RPr pr = run.rPr;
                if(pr == null || !pr.IsSetDstrike())
                    return false;
                return IsCTOnOff(pr.dstrike);
            }
            set
            {
                CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
                CT_OnOff dstrike = pr.IsSetDstrike() ? pr.dstrike : pr.AddNewDstrike();
                dstrike.val = value;//(value ? STOnOff.TRUE : STOnOff.FALSE);
            }
        }
        public bool IsSmallCaps
        {
            get
            {
                CT_RPr pr = run.rPr;
                if(pr == null || !pr.IsSetSmallCaps())
                    return false;
                return IsCTOnOff(pr.smallCaps);
            }
            set
            {
                CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
                CT_OnOff caps = pr.IsSetSmallCaps() ? pr.smallCaps : pr.AddNewSmallCaps();
                caps.val = value;//(value ? ST_OnOff.True : ST_OnOff.False);
            }
        }

        public bool IsCapitalized
        {
            get
            {
                CT_RPr pr = run.rPr;
                if(pr == null || !pr.IsSetCaps())
                    return false;
                return IsCTOnOff(pr.caps);
            }
            set
            {
                CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
                CT_OnOff caps = pr.IsSetCaps() ? pr.caps : pr.AddNewCaps();
                caps.val = value;//(value ? ST_OnOff.True : ST_OnOff.False);
            }
        }

        public bool IsShadowed
        {
            get
            {
                CT_RPr pr = run.rPr;
                if(pr == null || !pr.IsSetShadow())
                    return false;
                return IsCTOnOff(pr.shadow);
            }
            set
            {
                CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
                CT_OnOff shadow = pr.IsSetShadow() ? pr.shadow : pr.AddNewShadow();
                shadow.val = value;//(value ? ST_OnOff.True : ST_OnOff.False);
            }
        }

        public bool IsImprinted
        {
            get
            {
                CT_RPr pr = run.rPr;
                if(pr == null || !pr.IsSetImprint())
                    return false;
                return IsCTOnOff(pr.imprint);
            }
            set
            {
                CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
                CT_OnOff imprinted = pr.IsSetImprint() ? pr.imprint : pr.AddNewImprint();
                imprinted.val = value;//(value ? ST_OnOff.True : ST_OnOff.False);
            }
        }

        public bool IsEmbossed
        {
            get
            {
                CT_RPr pr = run.rPr;
                if(pr == null || !pr.IsSetEmboss())
                    return false;
                return IsCTOnOff(pr.emboss);
            }
            set
            {
                CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
                CT_OnOff emboss = pr.IsSetEmboss() ? pr.emboss : pr.AddNewEmboss();
                emboss.val = value;//(value ? ST_OnOff.True : ST_OnOff.False);
            }

        }



        [Obsolete]
        public void SetStrike(bool value)
        {
            CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
            CT_OnOff strike = pr.IsSetStrike() ? pr.strike : pr.AddNewStrike();
            strike.val = value;
        }

        /**
         * Specifies the alignment which shall be applied to the contents of this
         * run.in relation to the default appearance of the run.s text.
         * This allows the text to be repositioned as subscript or superscript without
         * altering the font size of the run.properties.
         *
         * @return VerticalAlign
         * @see VerticalAlign all possible value that could be Applyed to this run
         */
        public VerticalAlign Subscript
        {
            get
            {
                CT_RPr pr = run.rPr;
                return (pr != null && pr.IsSetVertAlign()) ?
                    EnumConverter.ValueOf<VerticalAlign, ST_VerticalAlignRun>(pr.vertAlign.val) : VerticalAlign.BASELINE;
            }
            set
            {
                CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
                CT_VerticalAlignRun ctValign = pr.IsSetVertAlign() ? pr.vertAlign : pr.AddNewVertAlign();
                ctValign.val = EnumConverter.ValueOf<ST_VerticalAlignRun, VerticalAlign>(value);
            }
        }
        /// <summary>
        /// Get the vanish (hidden text) value
        /// </summary>
        public bool IsVanish
        {
            get
            {
                var pr = GetRunProperties(false);
                return pr != null && pr.IsSetVanish() && IsCTOnOff(pr.vanish);
            }
            set
            {
                var pr = GetRunProperties(true);
                CT_OnOff vanish = pr.IsSetVanish() ? pr.vanish : pr.AddNewVanish();
                vanish.val = value;
            }
        }

        /// <summary>
        /// Gets or sets whether this run contains right-to-left text (OOXML §17.3.2.30).
        /// </summary>
        public bool IsRtl
        {
            get
            {
                var pr = GetRunProperties(false);
                return pr != null && pr.IsSetRtl() && IsCTOnOff(pr.rtl);
            }
            set
            {
                var pr = GetRunProperties(true);
                CT_OnOff rtl = pr.IsSetRtl() ? pr.rtl : pr.AddNewRtl();
                rtl.val = value;
            }
        }
        public int Kerning
        {
            get
            {
                CT_RPr pr = run.rPr;
                if(pr == null || !pr.IsSetKern())
                    return 0;
                return (int) pr.kern.val;
            }
            set
            {
                CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
                CT_HpsMeasure kernmes = pr.IsSetKern() ? pr.kern : pr.AddNewKern();
                kernmes.val = (ulong) value;
            }

        }
        public bool IsHighlighted
        {
            get
            {
                CT_RPr pr = GetRunProperties(false);
                if(pr == null || !pr.IsSetHighlight())
                    return false;
                if(pr.highlight.val == ST_HighlightColor.none)
                    return false;
                return true;
            }
        }
        public string TextHighlightColor
        {
            get
            {
                var pr = GetRunProperties(false);
                if(pr==null||!pr.IsSetHighlight())
                    return null;
                if(pr.highlight.val == ST_HighlightColor.none)
                    return null;
                return pr.highlight.val.ToString();
            }
            set
            {
                var pr = GetRunProperties(true);
                CT_Highlight highlight = pr.IsSetHighlight() ? pr.highlight : pr.AddNewHighlight();
                if(value == null)
                {
                    highlight.val = ST_HighlightColor.none;
                }
                else
                {
                    highlight.val = Enums.Parse<ST_HighlightColor>(value, true);
                }
            }
        }
        public string UnderlineColor
        {
            get
            {
                var underline = GetCTUnderline(false);
                if(underline?.color==null)
                    return "auto";
                return underline.color;
            }
            set
            {
                var underline = GetCTUnderline(true);
                underline.color = value.ToLower();
            }
        }
        public ST_Em EmphasisMark
        {
            get
            {
                CT_RPr pr = GetRunProperties(false);
                if(pr==null || !pr.IsSetEm())
                    return ST_Em.none;
                return pr.em.val;
            }
            set
            {
                CT_RPr pr = GetRunProperties(true);
                var em = pr.IsSetEm() ? pr.em : pr.AddNewEm();
                em.val=value;
            }
        }
        public int TextScale
        {
            get
            {
                CT_RPr pr = GetRunProperties(false);
                if(pr==null|| !pr.IsSetW())
                {
                    return 100;
                }
                return Int32.Parse(pr.w.val);
            }
            set
            {
                CT_RPr pr = GetRunProperties(true);
                var scale = pr.IsSetW() ? pr.w : pr.AddNewW();
                scale.val = value.ToString();
            }
        }

        /// <summary>
        /// Get or set the vertical alignment of the run.
        /// </summary>
        public ST_VerticalAlignRun VerticalAlignment
        {
            get
            {
                CT_RPr pr = GetRunProperties(false);
                if(pr==null || !pr.IsSetVertAlign())
                    return ST_VerticalAlignRun.baseline;
                return pr.vertAlign.val;
            }
            set
            {
                CT_RPr pr = GetRunProperties(true);
                CT_VerticalAlignRun vertAlign = pr.IsSetVertAlign() ? pr.vertAlign : pr.AddNewVertAlign();
                vertAlign.val =value;
            }
        }

        /// <summary>
        /// Set or get the highlight color for the run
        /// </summary>
        public ST_HighlightColor TextHightlightColor
        {
            get
            {
                var pr = GetRunProperties(false);
                if(pr==null||!pr.IsSetHighlight())
                    return ST_HighlightColor.none;
                return pr.highlight.val;
            }
            set
            {
                var pr = GetRunProperties(true);
                CT_Highlight highlight = pr.IsSetHighlight() ? pr.highlight : pr.AddNewHighlight();
                highlight.val = value;
            }
        }
        public int CharacterSpacing
        {
            get
            {
                CT_RPr pr = run.rPr;
                if(pr == null || !pr.IsSetSpacing())
                    return 0;
                return int.Parse(pr.spacing.val);
            }
            set
            {
                CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
                CT_SignedTwipsMeasure spc = pr.IsSetSpacing() ? pr.spacing : pr.AddNewSpacing();
                spc.val = value.ToString();
            }
        }

        /**
         * Specifies the fonts which shall be used to display the text contents of
         * this run. Specifies a font which shall be used to format all characters
         * in the ASCII range (0 - 127) within the parent run
         *
         * @return a string representing the font family
         */
        public String FontFamily
        {
            get
            {
                return GetFontFamily(FontCharRange.None);
            }
            set
            {
                SetFontFamily(value, FontCharRange.None);
            }
        }

        public string FontName
        {
            get { return FontFamily; }
        }
        /**
         * Gets the font family for the specified font char range.
         * If fcr is null, the font char range "ascii" is used
         *
         * @param fcr the font char range, defaults to "ansi"
         * @return  a string representing the font famil
         */
        public String GetFontFamily(FontCharRange fcr)
        {
            CT_RPr pr = run.rPr;
            if(pr == null || !pr.IsSetRFonts())
                return null;

            CT_Fonts fonts = pr.rFonts;
            switch(fcr == FontCharRange.None ? FontCharRange.Ascii : fcr)
            {
                default:
                case FontCharRange.Ascii:
                    return fonts.ascii;
                case FontCharRange.CS:
                    return fonts.cs;
                case FontCharRange.EastAsia:
                    return fonts.eastAsia;
                case FontCharRange.HAnsi:
                    return fonts.hAnsi;
            }
        }

        /**
         * Specifies the fonts which shall be used to display the text contents of
         * this run. The default handling for fcr == null is to overwrite the
         * ascii font char range with the given font family and also set all not
         * specified font ranges
         *
         * @param fontFamily
         * @param fcr FontCharRange or null for default handling
         */
        public void SetFontFamily(String fontFamily, FontCharRange fcr)
        {
            CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
            CT_Fonts fonts = pr.IsSetRFonts() ? pr.rFonts : pr.AddNewRFonts();

            if(fcr == FontCharRange.None)
            {
                fonts.ascii = (fontFamily);
                if(!fonts.IsSetHAnsi())
                {
                    fonts.hAnsi = (fontFamily);
                }
                if(!fonts.IsSetCs())
                {
                    fonts.cs = (fontFamily);
                }
                if(!fonts.IsSetEastAsia())
                {
                    fonts.eastAsia = (fontFamily);
                }
            }
            else
            {
                switch(fcr)
                {
                    case FontCharRange.Ascii:
                        fonts.ascii = (fontFamily);
                        break;
                    case FontCharRange.CS:
                        fonts.cs = (fontFamily);
                        break;
                    case FontCharRange.EastAsia:
                        fonts.eastAsia = (fontFamily);
                        break;
                    case FontCharRange.HAnsi:
                        fonts.hAnsi = (fontFamily);
                        break;
                }
            }
        }

        /**
         * Specifies the font size which shall be applied to all non complex script
         * characters in the contents of this run.when displayed.
         *
         * @return value representing the font size
         */
        public double FontSize
        {
            get
            {
                CT_RPr pr = run.rPr;
                return (pr != null && pr.IsSetSz()) ? pr.sz.val / 2.0 : -1;
            }
            set
            {
                CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
                if(value < 1)
                {
                    // fix for TestBug58922() in NPOI
                    pr.sz = null; // unset
                    return;
                }
                CT_HpsMeasure ctSize = pr.IsSetSz() ? pr.sz : pr.AddNewSz();
                ctSize.val = (ulong) (value * 2);
            }
        }

        /**
         * This element specifies the amount by which text shall be raised or
         * lowered for this run.in relation to the default baseline of the
         * surrounding non-positioned text. This allows the text to be repositioned
         * without altering the font size of the contents.
         * 
         * If the val attribute is positive, then the parent run.shall be raised
         * above the baseline of the surrounding text by the specified number of
         * half-points. If the val attribute is negative, then the parent run.shall
         * be lowered below the baseline of the surrounding text by the specified
         * number of half-points.
         *         * 
         * If this element is not present, the default value is to leave the
         * formatting applied at previous level in the style hierarchy. If this
         * element is never applied in the style hierarchy, then the text shall not
         * be raised or lowered relative to the default baseline location for the
         * contents of this run.
         * 
         * @return a big integer representing the amount of text shall be "moved"
         */
        public int TextPosition
        {
            get
            {
                CT_RPr pr = run.rPr;
                return (pr != null && pr.IsSetPosition()) ? int.Parse(pr.position.val)
                        : -1;
            }
            set
            {
                CT_RPr pr = run.IsSetRPr() ? run.rPr : run.AddNewRPr();
                CT_SignedHpsMeasure position = pr.IsSetPosition() ? pr.position : pr.AddNewPosition();
                position.val = (value.ToString());
            }
        }


        /**
         * 
         */
        public void RemoveBreak()
        {
            // TODO
        }

        /**
         * Specifies that a break shall be placed at the current location in the run
         * content. 
         * A break is a special character which is used to override the
         * normal line breaking that would be performed based on the normal layout
         * of the document's contents. 
         * @see #AddCarriageReturn() 
         */
        public void AddBreak()
        {
            run.AddNewBr();
        }

        /**
         * Specifies that a break shall be placed at the current location in the run
         * content.
         * A break is a special character which is used to override the
         * normal line breaking that would be performed based on the normal layout
         * of the document's contents.
         * <p>
         * The behavior of this break character (the
         * location where text shall be restarted After this break) shall be
         * determined by its type values.
         * </p>
         * @see BreakType
         */
        public void AddBreak(BreakType type)
        {
            CT_Br br = run.AddNewBr();
            br.type = EnumConverter.ValueOf<ST_BrType, BreakType>(type);
        }

        /**
         * Specifies that a break shall be placed at the current location in the run
         * content. A break is a special character which is used to override the
         * normal line breaking that would be performed based on the normal layout
         * of the document's contents.
         * <p>
         * The behavior of this break character (the
         * location where text shall be restarted After this break) shall be
         * determined by its type (in this case is BreakType.TEXT_WRAPPING as default) and clear attribute values.
         * </p>
         * @see BreakClear
         */
        public void AddBreak(BreakClear Clear)
        {
            CT_Br br = run.AddNewBr();
            br.type = EnumConverter.ValueOf<ST_BrType, BreakType>(BreakType.TEXTWRAPPING);
            br.clear = EnumConverter.ValueOf<ST_BrClear, BreakClear>(Clear);
        }

        /**
         * Specifies that a tab shall be placed at the current location in 
         *  the run content.
         */
        public void AddTab()
        {
            run.AddNewTab();
        }

        public void RemoveTab(int p)
        {
            run.RemoveTab(p);
        }

        /**
         * Specifies that a carriage return shall be placed at the
         * current location in the run.content.
         * A carriage return is used to end the current line of text in
         * WordProcess.
         * The behavior of a carriage return in run.content shall be
         * identical to a break character with null type and clear attributes, which
         * shall end the current line and find the next available line on which to
         * continue.
         * The carriage return character forced the following text to be
         * restarted on the next available line in the document.
         */
        public void AddCarriageReturn()
        {
            run.AddNewCr();
        }

        public void RemoveCarriageReturn(int i)
        {
            run.RemoveCr(i);
        }

        XWPFPicture AddPicture(Stream pictureData, int pictureType, String filename, int width, int height, Action<XWPFDocument, CT_Blip> extAct)
        {
            // Add the picture + relationship
            String relationId;
            XWPFPictureData picData;
            XWPFDocument doc=null;

            // Work out what to add the picture to, then add both the
            //  picture and the relationship for it
            // TODO Should we have an interface for this sort of thing?
            if(parent.Part is XWPFHeaderFooter headerFooter)
            {
                relationId = headerFooter.AddPictureData(pictureData, pictureType);
                picData = (XWPFPictureData) headerFooter.GetRelationById(relationId);
            }
            else if(parent.Part is XWPFComments comments)
            {
                relationId = comments.AddPictureData(pictureData, pictureType);
                picData = (XWPFPictureData) comments.GetRelationById(relationId);
            }
            else
            {
                doc = parent.Document;
                relationId = doc.AddPictureData(pictureData, pictureType);
                picData = (XWPFPictureData) doc.GetRelationById(relationId);
            }

            try
            {
                // Create the Drawing entry for it
                CT_Drawing Drawing = run.AddNewDrawing();
                CT_Inline inline = Drawing.AddNewInline();

                // Do the fiddly namespace bits on the inline
                // (We need full control of what goes where and as what)
                //CT_GraphicalObject tmp = new CT_GraphicalObject();
                //String xml =
                //    "<a:graphic xmlns:a=\"" + "http://schemas.openxmlformats.org/drawingml/2006/main" + "\">" +
                //    "<a:graphicData uri=\"" + "http://schemas.openxmlformats.org/drawingml/2006/picture" + "\">" +
                //    "<pic:pic xmlns:pic=\"" + "http://schemas.openxmlformats.org/drawingml/2006/picture" + "\" />" +
                //    "</a:graphicData>" +
                //    "</a:graphic>";
                //InputSource is = new InputSource(new StringReader(xml));
                //org.w3c.dom.Document doc = DocumentHelper.readDocument(is);
                //inline.set(XmlToken.Factory.parse(doc.getDocumentElement(), DEFAULT_XML_OPTIONS));

                inline.graphic = new CT_GraphicalObject();
                inline.graphic.graphicData = new CT_GraphicalObjectData();
                inline.graphic.graphicData.uri = "http://schemas.openxmlformats.org/drawingml/2006/picture";


                // Setup the inline
                inline.distT = (0);
                inline.distR = (0);
                inline.distB = (0);
                inline.distL = (0);

                NPOI.OpenXmlFormats.Dml.WordProcessing.CT_NonVisualDrawingProps docPr = inline.AddNewDocPr();
                long id = parent.Document.DrawingIdManager.ReserveNew();
                docPr.id = (uint) (id);
                /* This name is not visible in Word 2010 anywhere. */
                docPr.name = ("Drawing " + id);
                docPr.descr = (filename);

                NPOI.OpenXmlFormats.Dml.WordProcessing.CT_PositiveSize2D extent = inline.AddNewExtent();
                extent.cx = (width);
                extent.cy = (height);

                // Grab the picture object
                NPOI.OpenXmlFormats.Dml.Picture.CT_Picture pic = new OpenXmlFormats.Dml.Picture.CT_Picture();

                // Set it up
                NPOI.OpenXmlFormats.Dml.Picture.CT_PictureNonVisual nvPicPr = pic.AddNewNvPicPr();

                NPOI.OpenXmlFormats.Dml.CT_NonVisualDrawingProps cNvPr = nvPicPr.AddNewCNvPr();
                /* use "0" for the id. See ECM-576, 20.2.2.3 */
                cNvPr.id = (0);
                /* This name is not visible in Word 2010 anywhere */
                cNvPr.name = ("Picture " + id);
                cNvPr.descr = (filename);

                CT_NonVisualPictureProperties cNvPicPr = nvPicPr.AddNewCNvPicPr();
                cNvPicPr.AddNewPicLocks().noChangeAspect = true;

                CT_BlipFillProperties blipFill = pic.AddNewBlipFill();
                CT_Blip blip = blipFill.AddNewBlip();
                blip.embed = parent.Part.GetRelationId(picData);
                if(doc != null)
                {
                    extAct(doc, blip);
                }
                blipFill.AddNewStretch().AddNewFillRect();

                CT_ShapeProperties spPr = pic.AddNewSpPr();
                CT_Transform2D xfrm = spPr.AddNewXfrm();

                CT_Point2D off = xfrm.AddNewOff();
                off.x = (0);
                off.y = (0);

                NPOI.OpenXmlFormats.Dml.CT_PositiveSize2D ext = xfrm.AddNewExt();
                ext.cx = (width);
                ext.cy = (height);

                CT_PresetGeometry2D prstGeom = spPr.AddNewPrstGeom();
                prstGeom.prst = (ST_ShapeType.rect);
                prstGeom.AddNewAvLst();

                using(var ms = RecyclableMemory.GetStream())
                {
                    StreamWriter sw = new StreamWriter(ms);
                    pic.Write(sw, "pic:pic");
                    sw.Flush();
                    ms.Position = 0;
                    var sr = new StreamReader(ms);
                    var picXml = sr.ReadToEnd();
                    inline.graphic.graphicData.AddPicElement(picXml);
                }
                // Finish up
                XWPFPicture xwpfPicture = new XWPFPicture(pic, this);
                pictures.Add(xwpfPicture);
                return xwpfPicture;
            }
            catch(XmlException e)
            {
                throw new InvalidOperationException("XWPFRun.Addpicture error", e);
            }
        }

        public XWPFPicture AddSvg(Stream svgData, Stream altPictureData, int altPictureType, String filename, int width, int height)
        {
            return AddPicture(altPictureData, altPictureType, filename, width, height, (doc, blip) =>
            {
                String relationId = doc.AddPictureData(svgData, (int)PictureType.SVG);
                XWPFPictureData picData = (XWPFPictureData)doc.GetRelationById(relationId);
                var extLst = new CT_OfficeArtExtensionList();
                var extItem = new CT_OfficeArtExtension();
                extItem.uri = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";
                extItem.Any = "<asvg:svgBlip xmlns:asvg=\"http://schemas.microsoft.com/office/drawing/2016/SVG/main\" r:embed=\"" + picData.GetPackageRelationship().Id + "\"/>";
                extLst.ext.Add(extItem);
                blip.extLst = extLst;
            });
        }

        /**
         * Adds a picture to the run. This method handles
         *  attaching the picture data to the overall file.
         *  
         * @see NPOI.XWPF.UserModel.Document#PICTURE_TYPE_EMF
         * @see NPOI.XWPF.UserModel.Document#PICTURE_TYPE_WMF
         * @see NPOI.XWPF.UserModel.Document#PICTURE_TYPE_PICT
         * @see NPOI.XWPF.UserModel.Document#PICTURE_TYPE_JPEG
         * @see NPOI.XWPF.UserModel.Document#PICTURE_TYPE_PNG
         * @see NPOI.XWPF.UserModel.Document#PICTURE_TYPE_DIB
         *  
         * @param pictureData The raw picture data
         * @param pictureType The type of the picture, eg {@link Document#PICTURE_TYPE_JPEG}
         * @param width width in EMUs. To convert to / from points use {@link org.apache.poi.util.Units}
         * @param height height in EMUs. To convert to / from points use {@link org.apache.poi.util.Units}
         * @throws NPOI.Openxml4j.exceptions.InvalidFormatException 
         * @throws IOException 
         */
        public XWPFPicture AddPicture(Stream pictureData, int pictureType, String filename, int width, int height)
        {
            return AddPicture(pictureData, pictureType, filename, width, height, (doc, blip) => { });
        }

        /**
         * Returns the embedded pictures of the run. These
         *  are pictures which reference an external, 
         *  embedded picture image such as a .png or .jpg
         */
        public List<XWPFPicture> GetEmbeddedPictures()
        {
            return pictures;
        }
        public List<XWPFChart> GetEmbeddedCharts()
        {
            return charts;
        }
        public void SetStyle(string styleId)
        {
            CT_RPr pr = GetCTR().rPr;
            if(null == pr)
            {
                pr = GetCTR().AddNewRPr();
            }
            CT_String style = pr.rStyle != null ? pr.rStyle : pr.AddNewRStyle();
            style.val= styleId;
        }
        /// <summary>
        /// Return this run's style ID. If this run has no style (no run properties or properties without a style), an empty string is returned.
        /// </summary>
        /// <returns></returns>
        public string GetStyle()
        {
            CT_RPr pr = GetCTR().rPr;
            if(pr == null)
            {
                return "";
            }

            CT_String style = pr.rStyle;
            if(style == null)
            {
                return "";
            }

            return style.val;
        }

        /**
         * Add the xml:spaces="preserve" attribute if the string has leading or trailing white spaces
         *
         * @param xs    the string to check
         */
        static void preserveSpaces(CT_Text xs)
        {
            String text = xs.Value;
            if(text != null && text.Length>=1 && (text.StartsWith(' ') || text.EndsWith(' ')||text.StartsWith('\t')||text.EndsWith('\t')))
            {
                xs.space = "preserve";
            }
        }
        public String Lang
        {
            get
            {
                CT_RPr pr = GetRunProperties(false);
                Object lang = pr == null || !pr.IsSetLang() ? null : pr.lang.val;
                return (String) lang;
            }
            set
            {
                CT_RPr pr = GetRunProperties(true);
                CT_Language ctLang = pr.IsSetLang() ? pr.lang : pr.AddNewLang();
                ctLang.val = value;
            }
        }

        public string UnderlineThemeColor
        {
            get
            {
                var underline = GetCTUnderline(false);
                if(underline?.themeColor==null)
                    return "none";
                return underline.themeColor.ToString();
            }
            set
            {
                var underline = GetCTUnderline(true);
                if(value!=null)
                {
                    underline.themeColor = Enums.Parse<ST_ThemeColor>(value, true);
                }
            }
        }

        protected CT_RPr GetRunProperties(bool create)
        {
            CT_RPr pr = run.IsSetRPr() ? run.rPr : null;
            if(create && pr == null)
            {
                pr = run.AddNewRPr();
            }
            return pr;
        }

        internal CT_Inline AddChart(string chartRelId)
        {
            POIXMLDocumentPart chart = Document.GetRelationById(chartRelId);
            if(chart is XWPFChart)
            {
                charts.Add((XWPFChart) chart);
            }

            CT_Inline inline = run.AddNewDrawing().AddNewInline();

            inline.graphic = new CT_GraphicalObject();
            inline.graphic.graphicData = new CT_GraphicalObjectData();
            inline.graphic.graphicData.uri = "http://schemas.openxmlformats.org/drawingml/2006/picture";
            inline.graphic.graphicData.AddChartElement($"<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"{chartRelId}\" />");

            // Setup the inline with 0 margin
            inline.distT = (0);
            inline.distR = (0);
            inline.distB = (0);
            inline.distL = (0);

            OpenXmlFormats.Dml.WordProcessing.CT_NonVisualDrawingProps docPr = inline.AddNewDocPr();
            long id = parent.Document.DrawingIdManager.ReserveNew();
            docPr.id=(uint) id;
            //This name is not visible in Word anywhere.
            docPr.name ="chart " + id;

            return inline;
        }
    }
}

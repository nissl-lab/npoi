using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Xml;
using NPOI.OpenXml4Net.Util;

namespace NPOI.OpenXmlFormats.Vml
{
    public class CT_AlternateContent
    {
        private readonly Dictionary<string, string> requiredNamespaces = new Dictionary<string, string>();

        public string InnerXml { get; set; }
        public CT_AlternateContent()
        {
        }
        public static CT_AlternateContent Parse(XmlNode node, XmlNamespaceManager namespaceManager)
        {
            if (node == null)
                return null;

            var ac = new CT_AlternateContent();
            if (string.IsNullOrEmpty(node.InnerXml))
            {
                return ac;
            }
            ac.InnerXml = node.InnerXml;
            ac.ReadRequiredNamespaces(node);
            return ac;
        }

        // InnerXml only declares the prefixes used in element and attribute names,
        // but Requires names prefixes in its value and is invalid if they are not declared
        private void ReadRequiredNamespaces(XmlNode node)
        {
            foreach(XmlNode requires in node.SelectNodes("descendant::*[local-name()='Choice' and namespace-uri()='http://schemas.openxmlformats.org/markup-compatibility/2006']/@Requires"))
            {
                foreach(string prefix in requires.Value.Split((char[]) null, StringSplitOptions.RemoveEmptyEntries))
                {
                    string uri = node.GetNamespaceOfPrefix(prefix);
                    // mc is always written, xml and xmlns are reserved
                    if(prefix is not ("mc" or "xml" or "xmlns") && !string.IsNullOrEmpty(uri))
                    {
                        requiredNamespaces[prefix] = uri;
                    }
                }
            }
        }

        internal void Write(StreamWriter sw, string nodeName)
        {
            sw.WriteStart("mc", nodeName);
            sw.WriteAttribute("xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            foreach(KeyValuePair<string, string> ns in requiredNamespaces)
            {
                XmlHelper.WriteAttribute(sw, "xmlns:" + ns.Key, ns.Value);
            }
            if (this.InnerXml == null)
            {
                sw.Write("/>");
            }
            else
            {
                sw.Write('>');
                sw.Write(this.InnerXml);
                sw.WriteEndElement("mc", nodeName);
            }
        }
    }
}

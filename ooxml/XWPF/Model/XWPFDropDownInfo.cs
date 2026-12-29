using System.Collections.Generic;

namespace NPOI.XWPF.Model
{
    public class XWPFDropDownInfo
    {
        /// <summary>Optional Tag (w:tag) or Name (w:name) identifying the control.</summary>
        public string Tag { get; set; }

        /// <summary>Optional Title/Alias (w:alias) of the control.</summary>
        public string Title { get; set; }

        /// <summary>The currently selected value or null if nothing is selected.</summary>
        public string SelectedValue { get; set; }

        /// <summary>True if a real option (or custom comboBox text) is selected; false if still showing placeholder.</summary>
        public bool IsSelected { get; set; }

        /// <summary>All configured choices in the dropdown.</summary>
        public IList<string> Options { get; set; } = new List<string>();
    }
}
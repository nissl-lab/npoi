/* ====================================================================
   Licensed to the Apache Software Foundation (ASF) under one or more
   contributor license agreements.  See the NOTICE file distributed with
   this work for Additional inFormation regarding copyright ownership.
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

using Cysharp.Text;
using ExtendedNumerics;
using NPOI.SS.Format;
using NPOI.SS.Formula;
using NPOI.SS.Util;
using NPOI.Util;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace NPOI.SS.UserModel
{
    /**
     * HSSFDataFormatter contains methods for Formatting the value stored in an
     * Cell. This can be useful for reports and GUI presentations when you
     * need to display data exactly as it appears in Excel. Supported Formats
     * include currency, SSN, percentages, decimals, dates, phone numbers, zip
     * codes, etc.
     * 
     * Internally, Formats will be implemented using subclasses of <see cref="NPOI.SS.Util.FormatBase"/>
     * such as <see cref="NPOI.SS.Util.DecimalFormat"/> and <see cref="NPOI.SS.Util.SimpleDateFormat"/>. Therefore the
     * Formats used by this class must obey the same pattern rules as these FormatBase
     * subclasses. This means that only legal number pattern characters ("0", "#",
     * ".", "," etc.) may appear in number formats. Other characters can be
     * inserted <em>before</em> or <em> after</em> the number pattern to form a
     * prefix or suffix.
     * 
     * 
     * For example the Excel pattern <c>"$#,##0.00 "USD"_);($#,##0.00 "USD")"
     * </c> will be correctly Formatted as "$1,000.00 USD" or "($1,000.00 USD)".
     * However the pattern <c>"00-00-00"</c> is incorrectly Formatted by
     * DecimalFormat as "000000--". For Excel Formats that are not compatible with
     * DecimalFormat, you can provide your own custom {@link FormatBase} implementation
     * via <c>HSSFDataFormatter.AddFormat(String,FormatBase)</c>. The following
     * custom Formats are already provided by this class:
     * 
     * <pre>
     * <ul><li>SSN "000-00-0000"</li>
     *     <li>Phone Number "(###) ###-####"</li>
     *     <li>Zip plus 4 "00000-0000"</li>
     * </ul>
     * </pre>
     * 
     * If the Excel FormatBase pattern cannot be Parsed successfully, then a default
     * FormatBase will be used. The default number FormatBase will mimic the Excel General
     * FormatBase: "#" for whole numbers and "#.##########" for decimal numbers. You
     * can override the default FormatBase pattern with <c>
     * HSSFDataFormatter.setDefaultNumberFormat(FormatBase)</c>. <b>Note:</b> the
     * default FormatBase will only be used when a FormatBase cannot be Created from the
     * cell's data FormatBase string.
     *
     * <p>
     * Note that by default formatted numeric values are trimmed.
     * Excel formats can contain spacers and padding and the default behavior is to strip them off.
     * </p>
     * <p>Example:</p>
     * <p>
     * Consider a numeric cell with a value <code>12.343</code> and format <code>"##.##_ "</code>.
     *  The trailing underscore and space ("_ ") in the format adds a space to the end and Excel formats this cell as <code>"12.34 "</code>,
     *  but <code>DataFormatter</code> trims the formatted value and returns <code>"12.34"</code>.
     * </p>
     * You can enable spaces by passing the <code>emulateCSV=true</code> flag in the <code>DateFormatter</code> cosntructor.
     * If set to true, then the output tries to conform to what you get when you take an xls or xlsx in Excel and Save As CSV file:
     * <ul>
     *  <li>returned values are not trimmed</li>
     *  <li>Invalid dates are formatted as  255 pound signs ("#")</li>
     *  <li>simulate Excel's handling of a format string of all # when the value is 0.
     *   Excel will output "", <code>DataFormatter</code> will output "0".</li>
     * </ul>
     * <p>
     *  Some formats are automatically "localised" by Excel, eg show as mm/dd/yyyy when
     *   loaded in Excel in some Locales but as dd/mm/yyyy in others. These are always
     *   returned in the "default" (US) format, as stored in the file. 
     *  Some format strings request an alternate locale, eg 
     *   <code>[$-809]d/m/yy h:mm AM/PM</code> which explicitly requests UK locale.
     *   These locale directives are (currently) ignored.
     *  You can use {@link DateFormatConverter} to do some of this localisation if
     *   you need it. 
     */
    public class DataFormatter
    {
        private static readonly string defaultFractionWholePartFormat = "#";
        private static readonly string defaultFractionFractionPartFormat = "#/##";
        /** Pattern to find a number FormatBase: "0" or  "#" */
        private static readonly string numPattern = "[0#]+";

        /** Pattern to find "AM/PM" marker */
        private static readonly string amPmPattern = "((A|P)[M/P]*)";

        /** Quoted text, or an escaped character so that \" doesn't start quoted text */
        private static readonly Regex quotedTextPattern = new Regex("\\\\.|\"([^\"]*)\"", RegexOptions.Compiled);

        /** First candidate to stand for quoted text while a date format is converted, it's neither a letter nor whitespace */
        private const char LITERAL_PLACEHOLDER = '\ue100';

        /** Pattern to find formats with condition ranges e.g. [>=100] */
        private static Regex rangeConditionalPattern = new Regex(".*\\[\\s*(>|>=|<|<=|=)\\s*[0-9]*\\.*[0-9].*", RegexOptions.Compiled);

        /** A regex to find patterns like [$$-1009] and [$�-452]. 
         *  Note that we don't currently process these into locales 
         */
        private static Regex localePatternGroup = new Regex("(\\[\\$[^-\\]]*-[0-9A-Z]+\\])", RegexOptions.Compiled);

        /*
         * A regex to match the colour formattings rules.
         * Allowed colours are: Black, Blue, Cyan, Green,
         *  Magenta, Red, White, Yellow, "Color n" (1<=n<=56)
         */
        private static readonly Regex colorPattern = new Regex("(\\[BLACK\\])|(\\[BLUE\\])|(\\[CYAN\\])|(\\[GREEN\\])|" +
            "(\\[MAGENTA\\])|(\\[RED\\])|(\\[WHITE\\])|(\\[YELLOW\\])|" +
            "(\\[COLOR\\s*\\d\\])|(\\[COLOR\\s*[0-5]\\d\\])", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /**
         * A regex to identify a fraction pattern.
         * This requires that replaceAll("\\?", "#") has already been called 
         */
        private static readonly Regex fractionPattern = new Regex("(?:([#\\d]+)\\s+)?(#+)\\s*\\/\\s*([#\\d]+)", RegexOptions.Compiled);

        /**
         * A regex to strip junk out of fraction formats
         */
        private static readonly Regex fractionStripper = new Regex("(\"[^\"]*\")|([^ \\?#\\d\\/]+)", RegexOptions.Compiled);

        /**
         * A regex to detect if an alternate grouping character is used
         *  in a numeric format 
         */
        private static readonly Regex alternateGrouping = new Regex("([#0]([^.#0])[#0]{3})", RegexOptions.Compiled);
    
        /**
         * Cells formatted with a date or time format and which contain invalid date or time values
         *  show 255 pound signs ("#").
         */
        private static readonly string invalidDateTimeString;

        static DataFormatter()
        {
            using var buf = ZString.CreateStringBuilder();
            for (int i = 0; i < 255; i++) buf.Append('#');
            invalidDateTimeString = buf.ToString();
        }

        /**
         * The decimal symbols of the locale used for formatting values.
         */
        private readonly NumberFormatInfo decimalSymbols;

        /**
         * The date symbols of the locale used for formatting values.
         */
        private readonly DateTimeFormatInfo dateSymbols;

        /**
         * A default date format, if no date format was given
         */
        private readonly SimpleDateFormat defaultDateformat;

        /** <em>General</em> FormatBase for whole numbers. */
        //private static DecimalFormat generalWholeNumFormat = new DecimalFormat("0");
        private FormatBase generalNumberFormat;

        /** <em>General</em> FormatBase for decimal numbers. */
        //private static DecimalFormat generalDecimalNumFormat = new DecimalFormat("0.##########");

        /** A default FormatBase to use when a number pattern cannot be Parsed. */
        private FormatBase defaultNumFormat;
        private CultureInfo locale;
        
        /*
         * A map to cache formats.
         *  Map<String,FormatBase> Formats
         */
        private readonly Dictionary<string, FormatBase> formats;

        /** whether CSV friendly adjustments should be made to the formatted text **/
        private readonly bool emulateCSV = false;

        /** For logging any problems we find */
        private static readonly POILogger logger = POILogFactory.GetLogger(typeof(DataFormatter));
        /** stores if the locale should change according to {@link LocaleUtil#getUserLocale()} */
        private readonly bool localeIsAdapting;

        /** whether years in dates should be displayed with 4 digits even if the formatString specifies only 2 **/
        public bool Use4DigitYearsInAllDateFormats { get; set; } = false;

        /// <summary>
        /// If set to true, when you do not provide a <see cref="IFormulaEvaluator"/>,
        /// for cells with formulas, we will return the cached value for the cell (if available),
        /// otherwise - we return the formula itself.
        /// The default is false and this means we return the formula itself.
        /// </summary>
        public bool UseCachedValuesForFormulaCells { get; set; } = false;

        public DataFormatter()
            : this(false)
        {
        }

        /**
         * Creates a formatter using the {@link Locale#getDefault() default locale}.
         *
         * @param  emulateCSV whether to emulate CSV output.
         */
        public DataFormatter(bool emulateCSV)
            : this(CultureInfo.CurrentCulture, true, emulateCSV)
        {
            
        }

        /**
         * Creates a formatter using the given locale.
         */
        public DataFormatter(CultureInfo locale)
            : this(locale, false)
        {
            
        }

        /**
         * Creates a formatter using the given locale.
         *
         * @param  emulateCSV whether to emulate CSV output.
         */
        public DataFormatter(CultureInfo locale, bool emulateCSV)
            : this(locale, false, emulateCSV)
        {
            
        }

        /**
         * Constructor
         */
        public DataFormatter(CultureInfo culture, bool localeIsAdapting, bool emulateCSV)
        {
            this.localeIsAdapting = true;
            this.locale = culture;
            //localeChangedObservable.addObserver(this);
            // localeIsAdapting must be true prior to this first checkForLocaleChange call.
            //localeChangedObservable.checkForLocaleChange(culture);
            // set localeIsAdapting so subsequent checks perform correctly
            // (whether a specific locale was provided to this DataFormatter or DataFormatter should
            // adapt to the current user locale as the locale changes)
            this.localeIsAdapting = localeIsAdapting;
            this.emulateCSV = emulateCSV;

            dateSymbols = culture.DateTimeFormat;
            decimalSymbols = culture.NumberFormat;
            generalNumberFormat = new ExcelGeneralNumberFormat(culture);

            // default format in dot net is not same as in java
            defaultDateformat = new SimpleDateFormat(dateSymbols.FullDateTimePattern, dateSymbols);
            defaultDateformat.TimeZone = TimeZoneInfo.Local;

            formats = new Dictionary<string, FormatBase>();

            // init built-in Formats
            FormatBase zipFormat = ZipPlusFourFormat.Instance;
            AddFormat("00000\\-0000", zipFormat);
            AddFormat("00000-0000", zipFormat);

            FormatBase phoneFormat = PhoneFormat.Instance;
            // allow for FormatBase string variations
            AddFormat("[<=9999999]###\\-####;\\(###\\)\\ ###\\-####", phoneFormat);
            AddFormat("[<=9999999]###-####;(###) ###-####", phoneFormat);
            AddFormat("###\\-####;\\(###\\)\\ ###\\-####", phoneFormat);
            AddFormat("###-####;(###) ###-####", phoneFormat);

            FormatBase ssnFormat = SSNFormat.Instance;
            AddFormat("000\\-00\\-0000", ssnFormat);
            AddFormat("000-00-0000", ssnFormat);
        }

        /**
         * Return a FormatBase for the given cell if one exists, otherwise try to
         * Create one. This method will return <c>null</c> if the any of the
         * following is true:
         * <ul>
         * <li>the cell's style is null</li>
         * <li>the style's data FormatBase string is null or empty</li>
         * <li>the FormatBase string cannot be recognized as either a number or date</li>
         * </ul>
         *
         * @param cell The cell to retrieve a FormatBase for
         * @return A FormatBase for the FormatBase String
         */
        private FormatBase GetFormat(ICell cell, ConditionalFormattingEvaluator cfEvaluator)
        {
            if (cell == null) return null;

            ExcelNumberFormat numFmt = ExcelNumberFormat.From(cell, cfEvaluator);

            if (numFmt == null)
            {
                return null;
            }

            int formatIndex = numFmt.Idx;
            String formatStr = numFmt.Format;
             if (formatStr == null || formatStr.Trim().Length == 0)
             {
                 return null;
             }
             return GetFormat(cell.NumericCellValue, formatIndex, formatStr);
         }

         private FormatBase GetFormat(double cellValue, int formatIndex, String formatStrIn)
         {
            //      // Might be better to separate out the n p and z formats, falling back to p when n and z are not set.
            //      // That however would require other code to be re factored.
            //      String[] formatBits = formatStrIn.split(";");
            //      int i = cellValue > 0.0 ? 0 : cellValue < 0.0 ? 1 : 2; 
            //      string formatStr = (i < formatBits.length) ? formatBits[i] : formatBits[0];

            string formatStr = formatStrIn;
            int firstAt = formatStr.IndexOf(';');
            // Excel supports 2+ part conditional data formats, eg positive/negative/zero,
            //  or (>1000),(>0),(0),(negative). As Java doesn't handle these kinds
            //  of different formats for different ranges, just +ve/-ve, we need to 
            //  handle these ourselves in a special way.
            // For now, if we detect 2+ parts, we call out to CellFormat to handle it
            // TODO Going forward, we should really merge the logic between the two classes

            if (firstAt != -1 &&
                (firstAt != formatStr.LastIndexOf(';')
                 || rangeConditionalPattern.IsMatch(formatStr)
                ))
            {
                try
                {
                    // Ask CellFormat to get a formatter for it
                    CellFormat cfmt = CellFormat.GetInstance(locale, formatStr);
                    // CellFormat requires callers to identify date vs not, so do so
                    object cellValueO = (cellValue);
                    if (DateUtil.IsADateFormat(formatIndex, formatStr) &&
                        // don't try to handle Date value 0, let a 3 or 4-part format take care of it
                        (double)cellValueO != 0.0)
                    {
                        cellValueO = DateUtil.GetJavaDate(cellValue);
                    }
                    // Wrap and return (non-cachable - CellFormat does that)
                    return new CellFormatResultWrapper(cfmt.Apply(cellValueO), emulateCSV);
                }
                catch (Exception e)
                {
                    logger.Log(POILogger.WARN, "Formatting failed for format " + formatStr + ", falling back", e);
                }
            }

            // Excel supports positive/negative/zero, but java
            // doesn't, so we need to do it specially
            
            int lastAt = formatStr.LastIndexOf(';');
            // p and p;n are ok by default. p;n;z and p;n;z;s need to be fixed.
            if (firstAt != -1 && firstAt != lastAt)
            {
                int secondAt = formatStr.IndexOf(';', firstAt + 1);
                if (secondAt == lastAt)
                { // p;n;z
                    if (cellValue == 0.0)
                    {
                        formatStr = formatStr.Substring(lastAt + 1);
                    }
                    else
                    {
                        formatStr = formatStr.Substring(0, lastAt);
                    }
                }
                else
                {
                    if (cellValue == 0.0)
                    { // p;n;z;s
                        formatStr = formatStr.Substring(secondAt + 1, lastAt - (secondAt + 1));
                    }
                    else
                    {
                        formatStr = formatStr.Substring(0, secondAt);
                    }
                }
            }

            // Excel's # with value 0 will output empty where Java will output 0. This hack removes the # from the format.
            if (emulateCSV && cellValue == 0.0 && formatStr.Contains('#') && !formatStr.Contains('0'))
            {
                formatStr = formatStr.Replace("#", "");
            }

            // An invalid date is formatted as a number, so it can't share the cached formatter of the valid dates
            bool invalidDate = !DateUtil.IsValidExcelDate(cellValue) && DateUtil.IsADateFormat(formatIndex, formatStr);

            formats.TryGetValue(formatStr, out FormatBase format);
            if (format != null && !(invalidDate && format is ExcelStyleDateFormatter))
            {
                return format;
            }
            // Is it one of the special built in types, General or @?
            if (formatStr.Equals("General", StringComparison.CurrentCultureIgnoreCase) || "@".Equals(formatStr))
            {
                return generalNumberFormat;
            }

            // Build a formatter, and cache it
            format = CreateFormat(cellValue, formatIndex, formatStr);
            if (!invalidDate)
            {
                formats[formatStr] = format;
            }
            return format;
        }

        /**
         * Create and return a FormatBase based on the FormatBase string from a  cell's
         * style. If the pattern cannot be Parsed, return a default pattern.
         *
         * @param cell The Excel cell
         * @return A FormatBase representing the excel FormatBase. May return null.
         */
        public FormatBase CreateFormat(ICell cell)
        {

            int formatIndex = cell.CellStyle.DataFormat;
            string formatStr = cell.CellStyle.GetDataFormatString();
            return CreateFormat(cell.NumericCellValue, formatIndex, formatStr);
        }

        private FormatBase CreateFormat(double cellValue, int formatIndex, string sFormat)
        {
            // remove color Formatting if present
            string formatStr = colorPattern.Replace(sFormat, "");

            // Strip off the locale information, we use an instance-wide locale for everything
            MatchCollection matches = localePatternGroup.Matches(formatStr); 
            foreach (Match match in matches)
            {
                string matchedstring = match.Value;
                int beginpos = matchedstring.IndexOf('$') + 1;
                int endpos = matchedstring.IndexOf('-');
                string symbol = matchedstring.Substring(beginpos, endpos - beginpos);

                if (symbol.IndexOf('$') > -1)
                {
                    using var sb = ZString.CreateStringBuilder();

                    sb.Append(symbol.Substring(0, symbol.IndexOf('$')));
                    sb.Append('\\');
                    sb.Append(symbol.Substring(symbol.IndexOf('$'), symbol.Length- symbol.IndexOf('$')));
                    symbol = sb.ToString();
                }
                matchedstring = localePatternGroup.Replace(matchedstring, symbol); 

                formatStr = formatStr.Remove(match.Index, match.Length);
                formatStr = formatStr.Insert(match.Index, matchedstring);
            }

            // Check for special cases
            if (formatStr == null || formatStr.Trim().Length == 0)
            {
                return GetDefaultFormat(cellValue);
            }

            if ("General".Equals(formatStr, StringComparison.CurrentCultureIgnoreCase) || "@".Equals(formatStr))
            {
                return generalNumberFormat;
            }


            if (DateUtil.IsADateFormat(formatIndex, formatStr) &&
                    DateUtil.IsValidExcelDate(cellValue))
            {
                return CreateDateFormat(formatStr, cellValue);
            }

            // Excel supports fractions in format strings, which Java doesn't
            if (formatStr.Contains("#/") || formatStr.Contains("?/"))
            {
                String[] chunks = formatStr.Split(";".ToCharArray());
                for (int i = 0; i < chunks.Length; i++)
                {
                    string chunk = chunks[i].Replace("?", "#");
                    //Match matcher = fractionStripper.Match(chunk);
                    //chunk = matcher.Replace(" ");
                    chunk = fractionStripper.Replace(chunk, " ");
                    chunk = chunk.Replace(" +", " ");
                    Match fractionMatcher = fractionPattern.Match(chunk);
                    //take the first match
                    if (fractionMatcher.Success)
                    {
                        string wholePart = (fractionMatcher.Groups[1] == null || !fractionMatcher.Groups[1].Success) ? "" : defaultFractionWholePartFormat;
                        return new FractionFormat(wholePart, fractionMatcher.Groups[3].Value);
                    }
                }

                // Strip custom text in quotes and escaped characters for now as it can cause performance problems in fractions.
                //String strippedFormatStr = formatStr.replaceAll("\\\\ ", " ").replaceAll("\\\\.", "").replaceAll("\"[^\"]*\"", " ").replaceAll("\\?", "#");
                //System.out.println("formatStr: "+strippedFormatStr);
                return new FractionFormat(defaultFractionWholePartFormat, defaultFractionFractionPartFormat);
            }


            if (Regex.IsMatch(formatStr, numPattern))
            {
                return CreateNumberFormat(formatStr, cellValue);
            }
            if (emulateCSV)
            {
                return new ConstantStringFormat(cleanFormatForNumber(formatStr));
            }
            // TODO - when does this occur?
            return null;
        }

        string AdjustTo4DigitYearsIfConfigured(string format)
        {
            if(Use4DigitYearsInAllDateFormats)
            {
                int ypos2 = format.IndexOf("yy");
                
                if(ypos2 < 0)
                {
                    return format;
                }
                else
                {
                    int ypos3 = format.IndexOf("yyy");
                    int ypos4 = format.IndexOf("yyyy");
                    
                    if(ypos4 == ypos2)
                    {
                        string part1 = format.Substring(0, ypos2 + 4);
                        string part2 = format.Substring(ypos2 + 4);
                        return part1 + AdjustTo4DigitYearsIfConfigured(part2);
                    }
                    else if(ypos3 == ypos2)
                    {
                        return format;
                    }
                    else
                    {
                        string part1 = format.Substring(0, ypos2 + 2);
                        string part2 = format.Substring(ypos2 + 2);
                        
                        return part1 + "yy" + AdjustTo4DigitYearsIfConfigured(part2);
                    }
                }
            }
            return format;
        }

        private FormatBase CreateDateFormat(string pformatStr, double cellValue)
        {
            string formatStr = pformatStr.Replace("\"/\"", "/"); // "/" is escaped for no reason in: mm"/"dd"/"yyyy
            formatStr = formatStr.Replace("\"\"", "'");	// replace Excel quoting with Java style quoting

            // Take the quoted text out, as its letters are not format codes, e.g. d" de "mmmm" de "yyyy
            List<string> literals = new List<string>();
            char placeholder = LITERAL_PLACEHOLDER;
            while (formatStr.Contains(placeholder))
            {
                placeholder++; // the format itself has this character
            }
            formatStr = quotedTextPattern.Replace(formatStr, m =>
            {
                if (m.Value[0] == '\\')
                    return m.Value;
                literals.Add(m.Groups[1].Value);
                return placeholder.ToString();
            });

            formatStr = AdjustTo4DigitYearsIfConfigured(formatStr);
            formatStr = formatStr.Replace("\\-", "-");
            formatStr = formatStr.Replace("\\,", ",");
            formatStr = formatStr.Replace("\\.", ".");
            formatStr = formatStr.Replace("\\ ", " ");
            formatStr = formatStr.Replace("\\/", "/");
            formatStr = formatStr.Replace(";@", "");
            formatStr = formatStr.Replace("\\\\T", "'T'"); // Quote the T is iso8601 style dates

            bool hasAmPm = Regex.IsMatch(formatStr, amPmPattern);
            if (hasAmPm)
            {
                formatStr = Regex.Replace(formatStr, amPmPattern, "@");
            }
            formatStr = formatStr.Replace("@", "tt");


            // Convert excel date FormatBase to SimpleDateFormat.
            // Excel uses lower case 'm' for both minutes and months.
            // From Excel help:
            /*
              The "m" or "mm" code must appear immediately after the "h" or"hh"
              code or immediately before the "ss" code; otherwise, Microsoft
              Excel displays the month instead of minutes."
            */

            StringBuilder sb = new StringBuilder();

            char[] chars = formatStr.ToCharArray();
            bool mIsMonth = true;
            bool isElapsed = false;
            List<int> ms = new List<int>();
            for (int j = 0; j < chars.Length; j++)
            {
                char c = chars[j];
                if (c == '\'')
                {
                    sb.Append(c);
                    j++;

                    // skip until the next quote
                    while (j < chars.Length)
                    {
                        c = chars[j];
                        sb.Append(c);
                        if (c == '\'')
                        {
                            break;
                        }
                        j++;
                    }
                }
                else if (c == '[' && !isElapsed)
                {
                    isElapsed = true;
                    mIsMonth = false;
                    sb.Append(c);
                }
                else if (c == ']' && isElapsed)
                {
                    isElapsed = false;
                    sb.Append(c);
                }
                else if (isElapsed)
                {
                    if (c == 'h' || c == 'H')
                    {
                        sb.Append('H');
                    }
                    else if (c == 'm' || c == 'M')
                    {
                        sb.Append('m');
                    }
                    else if (c == 's' || c == 'S')
                    {
                        sb.Append('s');
                    }
                    else
                    {
                        sb.Append(c);
                    }
                }
                else if (c == 'h' || c == 'H')
                {
                    mIsMonth = false;
                    if (hasAmPm)
                    {
                        sb.Append('h');
                    }
                    else
                    {
                        sb.Append('H');
                    }
                }
                else if (c == 'm' || c == 'M')
                {
                    if (mIsMonth)
                    {
                        sb.Append('M');
                        ms.Add(
                                sb.Length - 1
                        );
                    }
                    else
                    {
                        sb.Append('m');
                    }
                }
                else if (c == 's' || c == 'S')
                {
                    sb.Append('s');
                    // if 'M' precedes 's' it should be minutes ('m')
                    foreach (int index in ms)
                    {
                        if (sb[index] == 'M')
                        {
                            sb[index] = 'm';
                        }
                    }
                    mIsMonth = true;
                    ms.Clear();
                }
                else if (char.IsLetter(c))
                {
                    mIsMonth = true;
                    ms.Clear();
                    if (c == 'y' || c == 'Y')
                    {
                        sb.Append('y');
                    }
                    else if (c == 'd' || c == 'D')
                    {
                        sb.Append('d');
                    }
                    else
                    {
                        sb.Append(c);
                    }
                }
                else
                {
                    if (Char.IsWhiteSpace(c))
                    {
                        ms.Clear();
                    }
                    sb.Append(c);
                }
            }
            formatStr = sb.ToString();

            // Put the quoted text back, as .NET literals
            string[] parts = formatStr.Split(placeholder);
            sb = new StringBuilder(parts[0]);
            for (int i = 1; i < parts.Length; i++)
            {
                sb.Append('\'').Append(literals[i - 1].Replace("\\", "\\\\").Replace("'", "\\'")).Append('\'');
                sb.Append(parts[i]);
            }
            formatStr = sb.ToString();

            try
            {
                //return new SimpleDateFormat(formatStr);
                return new ExcelStyleDateFormatter(formatStr, dateSymbols);
            }
            catch (ArgumentException)
            {

                // the pattern could not be Parsed correctly,
                // so fall back to the default number FormatBase
                return GetDefaultFormat(cellValue);
            }

        }

        private string cleanFormatForNumber(string formatStr)
        {
            StringBuilder sb = new StringBuilder(formatStr);

            if (emulateCSV)
            {
                // Requested spacers with "_" are replaced by a single space.
                // Full-column-width padding "*" are removed.
                // Not processing fractions at this time. Replace ? with space.
                // This matches CSV output.
                for (int i = 0; i < sb.Length; i++)
                {
                    char c = sb[i];
                    if (c == '_' || c == '*' || c == '?')
                    {
                        if (i > 0 && sb[i - 1] == '\\')
                        {
                            // It's escaped, don't worry
                            continue;
                        }
                        if (c == '?')
                        {
                            sb[i] = ' ';
                        }
                        else if (i < sb.Length - 1)
                        {
                            // Remove the character we're supposed
                            //  to match the space of / pad to the
                            //  column width with
                            if (c == '_')
                            {
                                sb[i + 1] = ' ';
                            }
                            else
                            {
                                sb.Remove(i + 1, 1);
                            }
                            // Remove the character too
                            sb.Remove(i, 1);
                            i--;
                        }
                    }
                }
            }
            else
            {
                // If they requested spacers, with "_",
                //  remove those as we don't do spacing
                // If they requested full-column-width
                //  padding, with "*", remove those too
                for (int i = 0; i < sb.Length; i++)
                {
                    char c = sb[i];
                    if (c == '_' || c == '*')
                    {
                        if (i > 0 && sb[i - 1] == '\\')
                        {
                            // It's escaped, don't worry
                            continue;
                        }
                        if (i < sb.Length - 1)
                        {
                            // Remove the character we're supposed
                            //  to match the space of / pad to the
                            //  column width with
                            sb.Remove(i + 1, 1);
                        }
                        // Remove the _ too
                        sb.Remove(i, 1);
                        i--;
                    }
                }
            }

            // Now, handle the other aspects like 
            //  quoting and scientific notation
            for (int i = 0; i < sb.Length; i++)
            {
                char c = sb[i];
                // remove quotes and back slashes
                if (c == '\\' || c == '"')
                {
                    sb.Remove(i, 1);
                    i--;

                    // for scientific/engineering notation
                }
                else if (c == '+' && i > 0 && sb[i - 1] == 'E')
                {
                    sb.Remove(i, 1);
                    i--;
                }
            }

            return sb.ToString();
        }

        private class InternalDecimalFormatWithScale : FormatBase
        {

            private static Regex endsWithCommas = new Regex("(,+)$", RegexOptions.Compiled);
            private BigDecimal? divider;
            private static BigDecimal ONE_THOUSAND = new BigDecimal(1000);
            private DecimalFormat df;
            private static string TrimTrailingCommas(string s)
            {
                return Regex.Replace(s, ",+$", "");
            }

            public InternalDecimalFormatWithScale(string pattern, NumberFormatInfo symbols)
            {
                df = new DecimalFormat(TrimTrailingCommas(pattern), symbols);
                //SetExcelStyleRoundingMode(df);
                Match endsWithCommasMatcher = endsWithCommas.Match(pattern);
                if(endsWithCommasMatcher.Success)
                {
                    string commas = endsWithCommasMatcher.Groups[1].Value;
                    BigDecimal temp = BigDecimal.One;
                    for(int i = 0; i < commas.Length; ++i)
                    {
                        temp = BigDecimal.Multiply(temp, ONE_THOUSAND);
                    }
                    divider = temp;
                }
                else
                {
                    divider = null;
                }
            }

            private object ScaleInput(object obj)
            {
                if(divider != null)
                {
                    if(obj is BigDecimal)
                    {
                        obj = BigDecimal.Divide((BigDecimal) obj, divider.Value);
                    }
                    else if(obj is double)
                    {
                        obj = (double) obj / ((double?) divider);
                    }
                    else if(obj is Int32 || obj is Int64 || obj is decimal)
                    {
                        obj = (BigDecimal) obj / divider;
                    }
                    else
                    {
                        throw new InvalidOperationException();
                    }
                }
                return obj;
            }

            public override string Format(object obj)
            {
                obj = ScaleInput(obj);
                return df.Format(obj, CultureInfo.CurrentCulture);
            }

            public override StringBuilder Format(object obj, StringBuilder toAppendTo, CultureInfo culture)
            {
                obj = ScaleInput(obj);
                return df.Format(obj, toAppendTo, culture);
            }
            public override object ParseObject(string source, int pos)
            {
                throw new InvalidOperationException();
            }
        }

        private FormatBase CreateNumberFormat(string formatStr, double cellValue)
        {
            // Check for alternate grouping BEFORE cleaning (backslash stripping) so that
            // escaped literal characters like \- are not misidentified as grouping chars.
            // eg for a format like #'##0 which wants 12'345 not 12,345
            Match agm = alternateGrouping.Match(formatStr);

            string format = cleanFormatForNumber(formatStr);
            NumberFormatInfo symbols = decimalSymbols;

            // Do we need to change the grouping character?
            if (agm.Success)
            {
                char grouping = agm.Groups[2].Value[0];
                // Only replace the grouping character if it is not the default
                // grouping character for the US locale (',') in order to enable
                // correct grouping for non-US locales.
                if (grouping != ',')
                {
                    symbols = locale.NumberFormat.Clone() as NumberFormatInfo;
                    symbols.NumberGroupSeparator = grouping.ToString();
                    string oldPart = agm.Groups[1].Value;
                    string newPart = oldPart.Replace(grouping, ',');
                    format = format.Replace(oldPart, newPart);
                }
            }

            try
            {
                //DecimalFormat df = new DecimalFormat(format, symbols);
                //setExcelStyleRoundingMode(df);
                return new InternalDecimalFormatWithScale(format, symbols);
            }
            catch (ArgumentException)
            {

                // the pattern could not be Parsed correctly,
                // so fall back to the default number FormatBase
                return GetDefaultFormat(cellValue);
            }
        }

        /**
         * Returns a default FormatBase for a cell.
         * @param cell The cell
         * @return a default FormatBase
         */
        public FormatBase GetDefaultFormat(ICell cell)
        {
            return GetDefaultFormat(cell.NumericCellValue);
        }
        private FormatBase GetDefaultFormat(double cellValue)
        {
            // for numeric cells try user supplied default
            if (defaultNumFormat != null)
            {
                return defaultNumFormat;

                // otherwise use general FormatBase
            }
            return generalNumberFormat;
        }

        /**
         * Returns the formatted value of an Excel date as a <tt>String</tt> based
         * on the cell's <code>DataFormat</code>. i.e. "Thursday, January 02, 2003"
         * , "01/02/2003" , "02-Jan" , etc.
         * <p/>
         * If any conditional format rules apply, the highest priority with a number format is used.
         * If no rules contain a number format, or no rules apply, the cell's style format is used.
         * If the style does not have a format, the default date format is applied.
         *
         * @param cell
         * @param cfEvaluator ConditionalFormattingEvaluator (if available)
         * @return
         */
        private String GetFormattedDateString(ICell cell, ConditionalFormattingEvaluator cfEvaluator)
        {
            FormatBase dateFormat = GetFormat(cell, cfEvaluator);
            if (dateFormat is ExcelStyleDateFormatter formatter) {
                // Hint about the raw excel value
                formatter.SetDateToBeFormatted(
                      cell.NumericCellValue
                );
            }
            var d = cell.DateCellValue;
            if (d == null)
                return "";
            return PerformDateFormatting((DateTime)d, dateFormat);
        }

        /**
         * Returns the formatted value of an Excel number as a <tt>String</tt>
         * based on the cell's <code>DataFormat</code>. Supported formats include
         * currency, percents, decimals, phone number, SSN, etc.:
         * "61.54%", "$100.00", "(800) 555-1234".
         * <p/>
         * Format comes from either the highest priority conditional format rule with a
         * specified format, or from the cell style.
         *
         * @param cell The cell
         * @param cfEvaluator if available, or null
         * @return a formatted number string
         */
        private String GetFormattedNumberString(ICell cell, ConditionalFormattingEvaluator cfEvaluator)
        {

            FormatBase numberFormat = GetFormat(cell, cfEvaluator);
            double d = cell.NumericCellValue;
            if (numberFormat == null)
            {
                return d.ToString(locale);
            }
            //return numberFormat.Format(d, currentCulture);
            string formatted = numberFormat.Format(d);
            if (formatted.StartsWith('.'))
                formatted = "0" + formatted;
            if (formatted.StartsWith("-."))
                formatted = "-0" + formatted.Substring(1);
            //return formatted.ReplaceFirst("E(\\d)", "E+$1"); // to match Excel's E-notation
            return Regex.Replace(formatted, "E(\\d)", "E+$1");
        }

        /**
         * Formats the given raw cell value, based on the supplied
         *  FormatBase index and string, according to excel style rules.
         * @see #FormatCellValue(Cell)
         */
        public string FormatRawCellContents(double value, int formatIndex, string formatString)
        {
            return FormatRawCellContents(value, formatIndex, formatString, false);
        }
        /**
         * Performs Excel-style date formatting, using the
         *  supplied Date and format
         */
        private string PerformDateFormatting(DateTime d, FormatBase dateFormat)
        {
            if (dateFormat != null)
            {
                return dateFormat.Format(d);
            }
            return defaultDateformat.Format(d);
        }
        /**
     * Formats the given raw cell value, based on the supplied
     *  format index and string, according to excel style rules.
     * @see #formatCellValue(Cell)
     */
        public string FormatRawCellContents(double value, int formatIndex, string formatString, bool use1904Windowing)
        {
            // Is it a date?
            if (DateUtil.IsADateFormat(formatIndex, formatString))
            {
                if (DateUtil.IsValidExcelDate(value))
                {
                    FormatBase dateFormat = GetFormat(value, formatIndex, formatString);

                    if (dateFormat is ExcelStyleDateFormatter formatter)
                    {
                        // Hint about the raw excel value
                        formatter.SetDateToBeFormatted(value);
                    }

                    DateTime d = DateUtil.GetJavaDate(value, use1904Windowing);
                    return PerformDateFormatting(d, dateFormat);
                }

                // RK: Invalid dates are 255 #s.
                if (emulateCSV)
                {
                    return invalidDateTimeString;
                }
            }
            // else Number
            FormatBase numberFormat = GetFormat(value, formatIndex, formatString);
            if (numberFormat == null)
            {
                return value.ToString(locale);
            }
            // When formatting 'value', double to text to BigDecimal produces more
            // accurate results than double to Double in JDK8 (as compared to
            // previous versions). However, if the value contains E notation, this
            // would expand the values, which we do not want, so revert to
            // original method.
            string result;
            string textValue = NumberToTextConverter.ToText(value);
            if (textValue.IndexOf('E') > -1)
            {
                result = numberFormat.Format(value);
            }
            else
            {
                result = numberFormat.Format(BigDecimal.Parse(textValue, System.Globalization.CultureInfo.InvariantCulture));
            }
            // Complete scientific notation by adding the missing +.
            if (result.Contains('E') && !result.Contains("E-"))
            {
                result = result.Replace("E", "E+");
            }
            return result;
        }

        /// <summary>
        /// Returns the Formatted value of a cell as a <c>String</c> regardless
        /// of the cell type. If the Excel FormatBase pattern cannot be Parsed then the
        /// cell value will be Formatted using a default FormatBase.
        /// 
        /// When passed a null or blank cell, this method will return an empty
        /// string (""). Formulas in formula type cells will not be evaluated.
        /// <see cref="UseCachedValuesForFormulaCells"/> controls how these cells are evaluated. 
        /// 
        /// </summary>
        /// <param name="cell">The cell</param>
        /// <returns>the Formatted cell value as a String</returns>
        public string FormatCellValue(ICell cell)
        {
            return FormatCellValue(cell, null);
        }

        /**
         * 
         * Returns the Formatted value of a cell as a <c>String</c> regardless
         * of the cell type. If the Excel FormatBase pattern cannot be Parsed then the
         * cell value will be Formatted using a default FormatBase.
         * 
         * When passed a null or blank cell, this method will return an empty
         * string (""). Formula cells will be evaluated using the given
         * {@link HSSFFormulaEvaluator} if the evaluator is non-null. If the
         * evaluator is null, then the formula string will be returned. The caller
         * is responsible for setting the currentRow on the evaluator
         *
         *
         * @param cell The cell (can be null)
         * @param evaluator The HSSFFormulaEvaluator (can be null)
         * @return a string value of the cell
         */
        public string FormatCellValue(ICell cell, IFormulaEvaluator evaluator)
        {
            return FormatCellValue(cell, evaluator, null);
        }

        /**
         * <p>
         * Returns the formatted value of a cell as a <tt>String</tt> regardless
         * of the cell type. If the Excel number format pattern cannot be parsed then the
         * cell value will be formatted using a default format.
         * </p>
         * <p>When passed a null or blank cell, this method will return an empty
         * String (""). Formula cells will be evaluated using the given
         * {@link FormulaEvaluator} if the evaluator is non-null. If the
         * evaluator is null, then the formula String will be returned. The caller
         * is responsible for setting the currentRow on the evaluator
         *</p>
         * <p>
         * When a ConditionalFormattingEvaluator is present, it is checked first to see
         * if there is a number format to apply.  If multiple rules apply, the last one is used.
         * If no ConditionalFormattingEvaluator is present, no rules apply, or the applied
         * rules do not define a format, the cell's style format is used.
         * </p>
         * <p>
         * The two evaluators should be from the same context, to avoid inconsistencies in cached values.
         *</p>
         *
         * @param cell The cell (can be null)
         * @param evaluator The FormulaEvaluator (can be null)
         * @param cfEvaluator ConditionalFormattingEvaluator (can be null)
         * @return a string value of the cell
         */
        public String FormatCellValue(ICell cell, IFormulaEvaluator evaluator, ConditionalFormattingEvaluator cfEvaluator)
        {
            if (cell == null)
            {
                return "";
            }

            CellType cellType = cell.CellType;

            if (cellType == CellType.Formula)
            {
                if (evaluator == null)
                {
                    if(UseCachedValuesForFormulaCells)
                    {
                        try
                        {
                            cellType = cell.CachedFormulaResultType;
                        }
                        catch(Exception)
                        {
                            return cell.CellFormula;
                        }
                    }
                    else
                    {
                        return cell.CellFormula;
                    }
                }
                else
                {
                    cellType = evaluator.EvaluateFormulaCell(cell);
                }
            }
            switch (cellType)
            {
                case CellType.Formula:
                    // should only occur if evaluator is null
                    return cell.CellFormula;

                case CellType.Numeric:

                    if (DateUtil.IsCellDateFormatted(cell, cfEvaluator))
                    {
                        return GetFormattedDateString(cell, cfEvaluator);
                    }
                    return GetFormattedNumberString(cell, cfEvaluator);

                case CellType.String:
                    return cell.RichStringCellValue.String;

                case CellType.Boolean:
                    return cell.BooleanCellValue ? "TRUE" : "FALSE";
                case CellType.Blank:
                    return "";
                case CellType.Error:
                    return FormulaError.ForInt(cell.ErrorCellValue).String;
            }
            throw new Exception("Unexpected celltype (" + cellType + ")");
        }


        /**
         * 
         * Sets a default number FormatBase to be used when the Excel FormatBase cannot be
         * Parsed successfully. <b>Note:</b> This is a fall back for when an error
         * occurs while parsing an Excel number FormatBase pattern. This will not
         * affect cells with the <em>General</em> FormatBase.
         * 
         * 
         * The value that will be passed to the FormatBase's FormatBase method (specified
         * by <c>java.text.FormatBase#FormatBase</c>) will be a double value from a
         * numeric cell. Therefore the code in the FormatBase method should expect a
         * <c>Number</c> value.
         * 
         *
         * @param FormatBase A FormatBase instance to be used as a default
         * @see java.text.FormatBase#FormatBase
         */
        public void SetDefaultNumberFormat(FormatBase format)
        {
            foreach (var key in formats.Keys)
            {
                if (formats[key] == generalNumberFormat)
                {
                    formats[key] = format;
                }
            }
            defaultNumFormat = format;
        }

        /**
         * Adds a new FormatBase to the available formats.
         * 
         * The value that will be passed to the FormatBase's FormatBase method (specified
         * by <c>java.text.FormatBase#FormatBase</c>) will be a double value from a
         * numeric cell. Therefore the code in the FormatBase method should expect a
         * <c>Number</c> value.
         * 
         * @param excelformatStr The data FormatBase string
         * @param FormatBase A FormatBase instance
         */
        public void AddFormat(string excelformatStr, FormatBase format)
        {
            formats[excelformatStr] = format;
        }

        // Some custom Formats

        /**
     * Update formats when locale has been changed
     *
     * @param observable usually this is our own Observable instance
     * @param localeObj only reacts on Locale objects
     */
        public void Update(IObservable<object> observable, object localeObj)
        {
            if (localeObj is not CultureInfo newLocale) return;
            if (newLocale.Equals(locale)) return;

            locale = newLocale;

            //dateSymbols = DateFormatSymbols.getInstance(currentCulture);
            //decimalSymbols = DecimalFormatSymbols.getInstance(currentCulture);
            generalNumberFormat = new ExcelGeneralNumberFormat(locale);

            // init built-in formats

            formats.Clear();
            FormatBase zipFormat = ZipPlusFourFormat.Instance;
            AddFormat("00000\\-0000", zipFormat);
            AddFormat("00000-0000", zipFormat);

            FormatBase phoneFormat = PhoneFormat.Instance;
            // allow for format string variations
            AddFormat("[<=9999999]###\\-####;\\(###\\)\\ ###\\-####", phoneFormat);
            AddFormat("[<=9999999]###-####;(###) ###-####", phoneFormat);
            AddFormat("###\\-####;\\(###\\)\\ ###\\-####", phoneFormat);
            AddFormat("###-####;(###) ###-####", phoneFormat);

            FormatBase ssnFormat = SSNFormat.Instance;
            AddFormat("000\\-00\\-0000", ssnFormat);
            AddFormat("000-00-0000", ssnFormat);
        }

        /**
         * Workaround until we merge {@link DataFormatter} with {@link CellFormat}.
         * Constant, non-cachable wrapper around a {@link CellFormatResult} 
         */
        private sealed class CellFormatResultWrapper : FormatBase
        {
            private readonly CellFormatResult result;
            private readonly bool emulateCSV;
            internal CellFormatResultWrapper(CellFormatResult result, bool emulateCSV)
            {
                this.emulateCSV = emulateCSV;
                this.result = result;
            }

            protected override StringBuilder Format(object obj, StringBuilder toAppendTo, int pos)
            {
                if (emulateCSV)
                {
                    return toAppendTo.Append(result.Text);
                }
                else
                {
                    return toAppendTo.Append(result.Text.Trim());
                }
            }

            public override StringBuilder Format(object obj, StringBuilder toAppendTo, CultureInfo culture)
            {
                throw new NotImplementedException();
            }

            public override object ParseObject(string source, int pos)
            {
                return null; // Not supported
            }
        }
    }
}
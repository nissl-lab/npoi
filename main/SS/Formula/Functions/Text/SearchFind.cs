using System;
using System.Collections.Generic;
using NPOI.SS.Formula.Eval;

namespace NPOI.SS.Formula.Functions
{
    public class SearchFind : Var2or3ArgFunction
    {

        // pattern token for '?': any single character
        private const int ANY_CHAR = -1;
        private static readonly char[] WILDCARDS = ['?', '*', '~'];

        private readonly bool _isCaseSensitive;

        public SearchFind(bool isCaseSensitive)
        {
            _isCaseSensitive = isCaseSensitive;
        }
        public override ValueEval Evaluate(int srcRowIndex, int srcColumnIndex, ValueEval arg0, ValueEval arg1)
        {
            try
            {
                String needle = TextFunction.EvaluateStringArg(arg0, srcRowIndex, srcColumnIndex);
                String haystack = TextFunction.EvaluateStringArg(arg1, srcRowIndex, srcColumnIndex);
                return Eval(haystack, needle, 0);
            }
            catch (EvaluationException e)
            {
                return e.GetErrorEval();
            }
        }
        public override ValueEval Evaluate(int srcRowIndex, int srcColumnIndex, ValueEval arg0, ValueEval arg1,
                ValueEval arg2)
        {
            try
            {
                String needle = TextFunction.EvaluateStringArg(arg0, srcRowIndex, srcColumnIndex);
                String haystack = TextFunction.EvaluateStringArg(arg1, srcRowIndex, srcColumnIndex);
                // evaluate third arg and convert from 1-based to 0-based index
                int startpos = TextFunction.EvaluateIntArg(arg2, srcRowIndex, srcColumnIndex) - 1;
                if (startpos < 0)
                {
                    return ErrorEval.VALUE_INVALID;
                }
                return Eval(haystack, needle, startpos);
            }
            catch (EvaluationException e)
            {
                return e.GetErrorEval();
            }
        }
        private ValueEval Eval(String haystack, String needle, int startIndex)
        {
            if (startIndex >= haystack.Length)
            {
                return ErrorEval.VALUE_INVALID;
            }
            
            int result;
            if (_isCaseSensitive)
            {
                result = haystack.IndexOf(needle, startIndex, StringComparison.Ordinal);
            }
            else if (HasWildcard(needle))
            {
                result = WildcardIndexOf(haystack.ToUpperInvariant(), needle.ToUpperInvariant(), startIndex);
            }
            else
            {
                result = haystack.IndexOf(needle, startIndex, StringComparison.OrdinalIgnoreCase);
            }
            if (result == -1)
            {
                return ErrorEval.VALUE_INVALID;
            }
            return new NumberEval(result + 1);
        }

        private static bool HasWildcard(String needle)
        {
            return needle.IndexOfAny(WILDCARDS) >= 0;
        }

        /// <summary>
        /// Search with the Excel wildcards. <c>?</c> matches any single character, <c>*</c> any sequence of
        /// characters, and <c>~</c> is dropped and makes the character after it literal, whatever it is.
        /// A <c>~</c> at the end of the pattern is a plain character.
        /// </summary>
        /// <remarks>
        /// The pattern is split at each <c>*</c>. The first part must match at the returned position, and each
        /// later part is taken at its earliest occurrence after the previous one. If that fails for the first
        /// position where the first part matches, it fails for every later position too.
        /// </remarks>
        /// <returns>the 0-based index of the first match at or after startIndex, or -1</returns>
        private static int WildcardIndexOf(String haystack, String pattern, int startIndex)
        {
            List<List<int>> parts = new List<List<int>> { new List<int>() };
            for (int i = 0; i < pattern.Length; i++)
            {
                char ch = pattern[i];
                if (ch == '*')
                {
                    parts.Add(new List<int>());
                }
                else if (ch == '?')
                {
                    parts[parts.Count - 1].Add(ANY_CHAR);
                }
                else
                {
                    if (ch == '~' && i + 1 < pattern.Length)
                    {
                        i++;
                        ch = pattern[i];
                    }
                    parts[parts.Count - 1].Add(ch);
                }
            }

            for (int start = startIndex; start + parts[0].Count <= haystack.Length; start++)
            {
                if (!MatchesAt(haystack, start, parts[0]))
                {
                    continue;
                }
                int pos = start + parts[0].Count;
                for (int p = 1; p < parts.Count; p++)
                {
                    List<int> next = parts[p];
                    while (pos + next.Count <= haystack.Length && !MatchesAt(haystack, pos, next))
                    {
                        pos++;
                    }
                    if (pos + next.Count > haystack.Length)
                    {
                        return -1;
                    }
                    pos += next.Count;
                }
                return start;
            }
            return -1;
        }

        private static bool MatchesAt(String haystack, int start, List<int> part)
        {
            for (int i = 0; i < part.Count; i++)
            {
                if (part[i] != ANY_CHAR && part[i] != haystack[start + i])
                {
                    return false;
                }
            }
            return true;
        }
    }
}

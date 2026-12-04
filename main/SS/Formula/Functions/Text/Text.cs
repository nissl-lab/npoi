using NPOI.SS.Formula.Eval;
using NPOI.SS.UserModel;
using System;

namespace NPOI.SS.Formula.Functions
{
    /**
	 * An implementation of the TEXT function
	 * TEXT returns a number value formatted with the given number formatting string. 
	 * This function is not a complete implementation of the Excel function, but
	 *  handles most of the common cases. All work is passed down to 
	 *  {@link DataFormatter} to be done, as this works much the same as the
	 *  display focused work that that does. 
	 */
    public class Text : Fixed2ArgFunction
    {
        public static DataFormatter Formatter = new DataFormatter();

        public override ValueEval Evaluate(int srcRowIndex, int srcColumnIndex, ValueEval arg0, ValueEval arg1)
        {
            ValueEval valueEval;

            try
            {
                ValueEval valueVe = OperandResolver.GetSingleValue(arg0, srcRowIndex, srcColumnIndex);
                ValueEval formatVe = OperandResolver.GetSingleValue(arg1, srcRowIndex, srcColumnIndex);
                try
                {
                    double? valueDouble = null;
                    string evaluated = null;
                    if(valueVe == BlankEval.instance)
                    {
                        valueDouble = 0.0;
                    }
                    else if(valueVe is BoolEval boolEval)
                    {
                        evaluated = boolEval.StringValue;
                    }
                    else if(valueVe is NumericValueEval numericValueEval)
                    {
                        valueDouble = numericValueEval.NumberValue;
                    }
                    else if(valueVe is StringEval stringEval)
                    {
                        evaluated = stringEval.StringValue;
                        valueDouble = OperandResolver.ParseDouble(evaluated);
                        if(double.IsNaN(valueDouble.Value))
                        {
                            try
                            {
                                valueDouble = DateUtil.ParseDateTime(evaluated);
                            }
                            catch(Exception ignored)
                            {
                                valueDouble = null;
                            }
                        }
                    }

                    if(valueDouble != null)
                    {
                        string format = FormatPatternValueEval2String(formatVe);
                        evaluated = Formatter.FormatRawCellContents(valueDouble.Value, -1, format);
                    }

                    valueEval = new StringEval(evaluated);
                }
                catch(Exception e)
                {
                    valueEval = ErrorEval.VALUE_INVALID;
                }
            }
            catch(EvaluationException e)
            {
                valueEval = e.GetErrorEval();
            }

            return valueEval;
        }

        /**
         * Using it instead of {@link OperandResolver#coerceValueToString(ValueEval)} in order to handle booleans differently.
         */
        private static string FormatPatternValueEval2String(ValueEval ve)
        {
            string format;
            if(ve is not BoolEval && ve is StringValueEval stringValueEval) {
                format = stringValueEval.StringValue;
            } else if(ve == BlankEval.instance)
            {
                format = "";
            }
            else
            {
                throw new ArgumentException("Unexpected eval class (" + ve.GetType().FullName + ")");
            }

            return format;
        }
    }
}

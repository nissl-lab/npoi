using NPOI.SS.Formula.Functions;
using NPOI.SS.Formula.Eval;
namespace NPOI.SS.Formula.Functions
{
    using System;
    /**
     * <p>Implementation for Excel QUOTIENT () function.</p>
     * <p>
     * <b>Syntax</b>:<br/> <b>QUOTIENT</b>(<b>Numerator</b>,<b>Denominator</b>)<br/>
     * </p>
     * <p>
     * Numerator     is the dividend.
     * Denominator     is the divisor.
     *
     * Returns the integer portion of a division. Use this function when you want to discard the remainder of a division.
     * </p>
     *
     * If either enumerator/denominator is non numeric, QUOTIENT returns the #VALUE! error value.
     * If denominator is Equals to zero, QUOTIENT returns the #DIV/0! error value.
     *
     * @author cedric dot walter @ gmail dot com
     */
    public class Quotient : Fixed2ArgFunction, FreeRefFunction
    {
        public static FreeRefFunction instance = new Quotient();
        public override ValueEval Evaluate(int srcRowIndex, int srcColumnIndex, ValueEval venumerator, ValueEval vedenominator)
        {

            double enumerator = 0;
            try
            {
                ValueEval ve = OperandResolver.GetSingleValue(venumerator, srcRowIndex, srcColumnIndex);
                enumerator = OperandResolver.CoerceValueToDouble(ve);
            }
            catch (EvaluationException e)
            {
                return e.GetErrorEval();
            }

            double denominator = 0;
            try
            {
                ValueEval ve = OperandResolver.GetSingleValue(vedenominator, srcRowIndex, srcColumnIndex);
                denominator = OperandResolver.CoerceValueToDouble(ve);
            }
            catch (EvaluationException e)
            {
                return e.GetErrorEval();
            }

            if (denominator == 0)
            {
                return ErrorEval.DIV_ZERO;
            }

            double quotient = enumerator / denominator;
            if (double.IsInfinity(quotient))
            {
                return ErrorEval.NUM_ERROR;
            }

            // Adding zero turns -0.0 into 0.0
            return new NumberEval(Math.Truncate(quotient) + 0.0);
        }

        public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
        {
            if (args.Length != 2)
            {
                return ErrorEval.VALUE_INVALID;
            }
            return Evaluate(ec.RowIndex, ec.ColumnIndex, args[0], args[1]);
        }
    }

}
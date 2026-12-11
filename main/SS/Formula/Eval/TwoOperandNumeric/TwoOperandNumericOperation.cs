using System;
using NPOI.SS.Formula.Functions;
using NPOI.Util;

namespace NPOI.SS.Formula.Eval
{

    public abstract class TwoOperandNumericOperation : Fixed2ArgFunction, IArrayFunction
    {
        private const double DoubleMinNormal = 2.2250738585072014E-308;

        protected double SingleOperandEvaluate(ValueEval arg, int srcCellRow, int srcCellCol)
        {
            ValueEval ve = OperandResolver.GetSingleValue(arg, srcCellRow, srcCellCol);
            return OperandResolver.CoerceValueToDouble(ve);
        }

        public ValueEval EvaluateArray(ValueEval[] args, int srcRowIndex, int srcColumnIndex)
        {
            if (args.Length != 2)
            {
                return ErrorEval.VALUE_INVALID;
            }
            
            return ArrayFunction._evaluateTwoArrayArgs(args[0], args[1], srcRowIndex, srcColumnIndex,
                (vA, vB) => {
                try
                {
                    double d0 = OperandResolver.CoerceValueToDouble(vA);
                    double d1 = OperandResolver.CoerceValueToDouble(vB);
                    return ToValueEval(Evaluate(d0, d1));
                }
                catch(EvaluationException e)
                {
                    return e.GetErrorEval();
                }
                });
        }

        private ValueEval ToValueEval(double result)
        {
            if(result == 0.0)
            { // this '==' matches +0.0 and -0.0
                // Excel converts -0.0 to +0.0 for '*', '/', '%', '+' and '^'
                if(!(this is SubtractEval)) {
                    return NumberEval.ZERO;
                }
            }
            else if(Math.Abs(result) < DoubleMinNormal)
            {
                // Excel does not support subnormal numbers: underflow gives 0
                return NumberEval.ZERO;
            }
            if(double.IsNaN(result) || Double.IsInfinity(result))
            {
                return ErrorEval.NUM_ERROR;
            }
            return new NumberEval(result);
        }

        public override ValueEval Evaluate(int srcRowIndex, int srcColumnIndex, ValueEval arg0, ValueEval arg1)
        {
            try
            {
                double d0 = SingleOperandEvaluate(arg0, srcRowIndex, srcColumnIndex);
                double d1 = SingleOperandEvaluate(arg1, srcRowIndex, srcColumnIndex);
                return ToValueEval(Evaluate(d0, d1));
            }
            catch (EvaluationException e)
            {
                return e.GetErrorEval();
            }
        }

        internal static double EvaluateWithDecimal(double left, double right, double doubleResult,
            Func<decimal, decimal, decimal> operation, bool preserveOperandPrecision = false)
        {
            try
            {
                decimal decimalLeft = DecimalConversion.ToDecimal(left);
                decimal decimalRight = DecimalConversion.ToDecimal(right);
                if ((decimalLeft == 0m && left != 0.0) || (decimalRight == 0m && right != 0.0))
                {
                    return doubleResult;
                }

                // Multiplication must retain precision in values such as the result of 1/3.
                if (preserveOperandPrecision &&
                    (DecimalConversion.ToDouble(decimalLeft) != left || DecimalConversion.ToDouble(decimalRight) != right))
                {
                    return doubleResult;
                }

                decimal result = operation(decimalLeft, decimalRight);
                if (result == 0m && doubleResult != 0.0 && Math.Abs(doubleResult) < 1e-28)
                {
                    return doubleResult;
                }

                return DecimalConversion.ToDouble(result);
            }
            catch (OverflowException)
            {
                return doubleResult;
            }
        }

        public abstract double Evaluate(double d0, double d1);

        public static NPOI.SS.Formula.Functions.Function AddEval = new AddEval();
        public static NPOI.SS.Formula.Functions.Function DivideEval = new DivideEval();
        public static NPOI.SS.Formula.Functions.Function MultiplyEval = new MultiplyEval();
        public static NPOI.SS.Formula.Functions.Function PowerEval = new PowerEval();
        public static NPOI.SS.Formula.Functions.Function SubtractEval = new SubtractEval();

        private sealed class ArrayEval : MatrixFunction.TwoArrayArg
        {
            readonly Func<double, double, double> _evaluateFunc = null;
            public ArrayEval(Func<double, double, double> evalFunc)
            {
                _evaluateFunc = evalFunc;
            }

            private readonly MatrixFunction.MutableValueCollector instance = new MatrixFunction.MutableValueCollector(true, true);

            protected override double[] CollectValues(ValueEval arg)
            {
                return instance.collectValues(arg);
            }

            protected override double[,] Evaluate(double[,] d1, double[,] d2)
            {
                int width = d1.GetLength(1) < d2.GetLength(1) ? d1.GetLength(1) : d2.GetLength(1);
                int height = (d1.GetLength(0) < d2.GetLength(0)) ? d1.GetLength(0) : d2.GetLength(0);

                double[,] result = new double[height, width];

                for (int j = 0; j < height; j++) {
                    for (int i = 0; i < width; i++) {
                        result[j, i] = _evaluateFunc(d1[j, i], d2[j, i]);

                    }
                }
                return result;
            }
        }
    }
}
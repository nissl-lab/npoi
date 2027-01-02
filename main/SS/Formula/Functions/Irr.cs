/* ====================================================================
   Licensed to the Apache Software Foundation (ASF) under one or more
   contributor license agreements.  See the NOTICE file distributed with
   this work for additional information regarding copyright ownership.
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

namespace NPOI.SS.Formula.Functions
{
    using System;
    using NPOI.SS.Formula.Eval;

    /// <summary>
    /// Calculates the internal rate of return.
    /// <para>
    ///     Syntax is IRR(values) or IRR(values,guess)
    /// </para>
    /// </summary>
    /// <see href="http://en.wikipedia.org/wiki/Internal_rate_of_return#Numerical_solution">Wikipedia on IRR</see>
    /// <see href="http://office.microsoft.com/en-us/excel-help/irr-HP005209146.aspx">Excel IRR</see>
    public class Irr : Function
    {
        private const int MAX_ITERATION_COUNT = 1000;
        private const double ABSOLUTE_ACCURACY = 1E-7;

        // Rates at or below -100% are meaningless, and NPV blows up as the rate approaches -1. The grid
        // starts just above -1 and is dense there. An even number of roots inside one gap is missed.
        private static readonly double[] BRACKET_GRID = CreateBracketGrid();

        private static double[] CreateBracketGrid()
        {
            double[] grid = new double[8 + 20 + 7];
            int n = 0;
            for (int e = 9; e >= 2; e--)
            {
                grid[n++] = -1 + Math.Pow(10, -e);
            }
            for (int i = -9; i <= 10; i++)
            {
                grid[n++] = i / 10.0;
            }
            foreach (double rate in new double[] { 2, 3, 5, 10, 100, 1000, 10000 })
            {
                grid[n++] = rate;
            }
            return grid;
        }

        public ValueEval Evaluate(ValueEval[] args, int srcRowIndex, int srcColumnIndex)
        {
            if (args.Length == 0 || args.Length > 2)
            {
                // Wrong number of arguments
                return ErrorEval.VALUE_INVALID;
            }

            try
            {
                double[] values = AggregateFunction.ValueCollector.CollectValues(args[0]);
                double guess;
                if (args.Length == 2)
                {
                    guess = NumericFunction.SingleOperandEvaluate(args[1], srcRowIndex, srcColumnIndex);
                }
                else
                {
                    guess = 0.1d;
                }
                double result = irr(values, guess);
                NumericFunction.CheckValue(result);
                return new NumberEval(result);
            }
            catch (EvaluationException e)
            {
                return e.GetErrorEval();
            }
        }

        /**
         * Computes the internal rate of return using an estimated irr of 10 percent.
         *
         * @param income the income values.
         * @return the irr.
         */
        public static double irr(double[] income)
        {
            return irr(income, 0.1d);
        }


        /**
         * Calculates IRR in two stages. Plain Newton-Raphson runs first from the guess. If it does not
         * converge, or converges to a rate at or below -100%, which has no financial meaning, a bracketed
         * Newton-Raphson takes over: it looks for two rates whose NPVs have opposite signs and keeps every
         * step between them, with bisection where Newton-Raphson is unusable.
         *
         * @param values        the income values.
         * @param guess         the initial guess of irr.
         * @return the irr value. The method returns <code>Double.NaN</code>
         *  if no rate with zero NPV could be found
         *
         * @see <a href="http://en.wikipedia.org/wiki/Internal_rate_of_return#Numerical_solution">
         *     http://en.wikipedia.org/wiki/Internal_rate_of_return#Numerical_solution</a>
         * @see <a href="http://en.wikipedia.org/wiki/Newton%27s_method">
         *     http://en.wikipedia.org/wiki/Newton%27s_method</a>
         */
        public static double irr(double[] values, double guess)
        {
            // Without a positive and a negative value, no rate gives an NPV of zero (or, if all the values
            // are zero, every rate does) and Excel gives #NUM!
            bool hasPositive = false;
            bool hasNegative = false;
            foreach (double value in values)
            {
                hasPositive |= value > 0;
                hasNegative |= value < 0;
            }
            if (!hasPositive || !hasNegative)
            {
                return Double.NaN;
            }

            double result = NewtonIrr(values, guess);
            if (!Double.IsNaN(result) && result > -1)
            {
                return result;
            }
            return BracketedIrr(values, guess);
        }

        /**
         * Unguarded Newton-Raphson from the guess. Returns <code>Double.NaN</code> when it diverges.
         */
        private static double NewtonIrr(double[] values, double guess)
        {
            double x0 = guess;

            for (int i = 0; i < MAX_ITERATION_COUNT; i++)
            {
                // the value of the function (NPV) and its derivate can be calculated in the same loop
                double factor = 1.0 + x0;
                double denominator = factor;
                if (denominator == 0)
                {
                    return Double.NaN;
                }

                double fValue = values[0];
                double fDerivative = 0;
                for (int k = 1; k < values.Length; k++)
                {
                    double value = values[k];
                    fValue += value / denominator;
                    denominator *= factor;
                    fDerivative -= k * value / denominator;
                }

                // the essense of the Newton-Raphson Method
                if (fDerivative == 0)
                {
                    return Double.NaN;
                }
                double x1 = x0 - fValue / fDerivative;

                if (Math.Abs(x1 - x0) <= ABSOLUTE_ACCURACY)
                {
                    return x1;
                }

                x0 = x1;
            }
            // maximum number of iterations is exceeded
            return Double.NaN;
        }

        /**
         * Newton-Raphson that stays inside a bracket, used when {@link #NewtonIrr(double[], double)}
         * diverges or leaves the domain.
         */
        private static double BracketedIrr(double[] values, double guess)
        {
            double[] bracket = FindBracket(values, guess);
            if (bracket == null)
            {
                return Double.NaN;
            }
            double lo = bracket[0];
            double flo = bracket[1];
            double hi = bracket[2];
            if (lo == hi)
            {
                return lo;
            }
            // orient the bracket so that npv(lo) < 0 < npv(hi)
            if (flo > 0)
            {
                double t = lo;
                lo = hi;
                hi = t;
            }
            double rts = (Math.Min(lo, hi) < guess && guess < Math.Max(lo, hi))
                    ? guess : 0.5 * (lo + hi);
            double dxold = Math.Abs(hi - lo);
            double dx = dxold;
            double f = Npv(values, rts);
            double df = NpvDerivative(values, rts);
            for (int i = 0; i < MAX_ITERATION_COUNT; i++)
            {
                // Newton is unusable when NPV or its derivative overflowed (close to -1), when the
                // derivative is 0, when the step would leave the bracket, or when it is not converging
                // fast enough (would not halve the bracket).
                bool newtonUnusable = !IsFinite(f) || !IsFinite(df)
                        || df == 0
                        || ((rts - hi) * df - f) * ((rts - lo) * df - f) > 0
                        || Math.Abs(2.0 * f) > Math.Abs(dxold * df);
                dxold = dx;
                if (newtonUnusable)
                {
                    // bisection step
                    dx = 0.5 * (hi - lo);
                    rts = lo + dx;
                    if (lo == rts)
                    {
                        return rts;
                    }
                }
                else
                {
                    // Newton-Raphson step
                    dx = f / df;
                    double tmp = rts;
                    rts -= dx;
                    if (tmp == rts)
                    {
                        return rts;
                    }
                }
                if (Math.Abs(dx) < ABSOLUTE_ACCURACY)
                {
                    return rts;
                }
                f = Npv(values, rts);
                df = NpvDerivative(values, rts);
                // A NaN NPV (inf - inf next to -1) must not move either end, because its sign is unknown.
                if (f < 0)
                {
                    lo = rts;
                }
                else if (f > 0)
                {
                    hi = rts;
                }
            }
            return Double.NaN;
        }

        /**
         * Scans BRACKET_GRID for two adjacent rates whose NPVs have opposite signs. With several such
         * brackets (multiple IRR roots), the one that contains the guess or is closest to it wins.
         *
         * @return {lo, npv(lo), hi, npv(hi)}, or {x, 0, x, 0} if a grid point is an exact root, or
         *  <code>null</code> if NPV never changes sign on the grid
         */
        private static double[] FindBracket(double[] values, double guess)
        {
            double[] grid = BRACKET_GRID;
            if (guess > -1 && guess <= 10000 && Array.BinarySearch(BRACKET_GRID, guess) < 0)
            {
                grid = new double[BRACKET_GRID.Length + 1];
                Array.Copy(BRACKET_GRID, grid, BRACKET_GRID.Length);
                grid[grid.Length - 1] = guess;
                Array.Sort(grid);
            }
            double[] best = null;
            double bestDistance = Double.PositiveInfinity;
            double prevX = Double.NaN;
            double prevF = Double.NaN;
            foreach (double x in grid)
            {
                double fx = Npv(values, x);
                if (Double.IsNaN(fx))
                {
                    continue;
                }
                if (fx == 0)
                {
                    return new double[] { x, 0, x, 0 };
                }
                if (!Double.IsNaN(prevX) && (fx < 0) != (prevF < 0))
                {
                    double distance = (prevX <= guess && guess <= x)
                            ? 0.0
                            : Math.Min(Math.Abs(guess - prevX), Math.Abs(guess - x));
                    if (distance < bestDistance)
                    {
                        bestDistance = distance;
                        best = new double[] { prevX, prevF, x, fx };
                    }
                }
                prevX = x;
                prevF = fx;
            }
            return best;
        }

        /**
         * NPV computed via powers of 1/(1+x), so that rates very close to -1 overflow to infinity, which
         * still has a sign, instead of dividing by a denominator that underflowed to 0.
         */
        private static double Npv(double[] values, double x)
        {
            double y = 1.0 / (1.0 + x);
            double f = 0;
            double p = 1;
            foreach (double value in values)
            {
                f += value * p;
                p *= y;
            }
            return f;
        }

        /** First derivative of {@link #Npv(double[], double)} with respect to x. */
        private static double NpvDerivative(double[] values, double x)
        {
            double y = 1.0 / (1.0 + x);
            double df = 0;
            double p = y;
            for (int k = 1; k < values.Length; k++)
            {
                p *= y;
                df -= k * values[k] * p;
            }
            return df;
        }

        private static bool IsFinite(double value)
        {
            return !Double.IsNaN(value) && !Double.IsInfinity(value);
        }
    }
}
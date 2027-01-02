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
using System;
using NPOI.SS.Formula.Eval;
using NPOI.Util;

namespace NPOI.SS.Formula.Functions
{
    /**
     * Implements the Excel Rate function
     */
    public class Rate : Function
    {
        private static readonly POILogger Logger = POILogFactory.GetLogger(typeof(Rate));

        private const double Tolerance = 1e-8;

        public ValueEval Evaluate(ValueEval[] args, int srcRowIndex, int srcColumnIndex)
        {
            if(args.Length < 3)
            { //First 3 parameters are mandatory
                return ErrorEval.VALUE_INVALID;
            }

            double periods, payment, present_val, future_val = 0, type = 0, estimate = 0.1, rate;

            try
            {
                ValueEval v1 = OperandResolver.GetSingleValue(args[0], srcRowIndex, srcColumnIndex);
                ValueEval v2 = OperandResolver.GetSingleValue(args[1], srcRowIndex, srcColumnIndex);
                ValueEval v3 = OperandResolver.GetSingleValue(args[2], srcRowIndex, srcColumnIndex);
                ValueEval v4 = null;
                if(args.Length >= 4)
                    v4 = OperandResolver.GetSingleValue(args[3], srcRowIndex, srcColumnIndex);
                ValueEval v5 = null;
                if(args.Length >= 5)
                    v5 = OperandResolver.GetSingleValue(args[4], srcRowIndex, srcColumnIndex);
                ValueEval v6 = null;
                if(args.Length >= 6)
                    v6 = OperandResolver.GetSingleValue(args[5], srcRowIndex, srcColumnIndex);

                periods = OperandResolver.CoerceValueToDouble(v1);
                payment = OperandResolver.CoerceValueToDouble(v2);
                present_val = OperandResolver.CoerceValueToDouble(v3);
                if(args.Length >= 4)
                    future_val = OperandResolver.CoerceValueToDouble(v4);
                if(args.Length >= 5)
                    type = OperandResolver.CoerceValueToDouble(v5);
                if(args.Length >= 6)
                    estimate = OperandResolver.CoerceValueToDouble(v6);
                rate = CalculateRate(periods, payment, present_val, future_val, type, estimate);

                CheckValue(rate);
            }
            catch(EvaluationException e)
            {
                Logger.Log(POILogger.ERROR, "Can't evaluate rate function");
                return e.GetErrorEval();
            }

            return new NumberEval(rate);
        }

        /// <summary>
        /// Compute the rate of interest per period: the root, found with Newton's method, of
        /// <c>pv*(1+rate)^nper + pmt*(1+rate*type)*((1+rate)^nper-1)/rate + fv</c>
        /// </summary>
        /// <param name="nper">Number of compounding periods</param>
        /// <param name="pmt">Payment</param>
        /// <param name="pv">Present Value</param>
        /// <param name="fv">Future value</param>
        /// <param name="type">When payments are due ('begin' (1) or 'end' (0))</param>
        /// <param name="guess">Starting guess for solving the rate of interest</param>
        /// <returns>rate of interest per period or NaN if the solution didn't converge</returns>
        static double CalculateRate(double nper, double pmt, double pv, double fv, double type, double guess)
        {
            // If money flows in only one direction, nothing offsets it: only a rate of -100% makes the function 0.
            if(Math.Min(pmt, Math.Min(pv, fv)) >= 0 || Math.Max(pmt, Math.Max(pv, fv)) <= 0)
                return double.NaN;

            // Add the first or last payment to the value due at the same time. If the two offset each other, only the
            // other terms show whether a rate next to -100%, where these are small, is a root.
            double first = pv + pmt * type;
            double last = fv + pmt * (1 - type);

            // Newton's method can step over the root next to the guess, to another root or to a rate below -100%,
            // which is not a solution. Discounting the function keeps its roots but changes its slope, so search
            // with both forms and return the root closer to the guess.
            double rate = FindRoot(nper, pmt, first, last, guess, false);
            double discountedRate = FindRoot(nper, pmt, first, last, guess, true);

            bool isValid = IsRoot(rate, nper, pmt, first, last);
            // If no rate fits, the discounted search can run off to a huge rate, where its function rounds to 0.
            bool isDiscountedValid = discountedRate < 1e10 && IsRoot(discountedRate, nper, pmt, first, last);

            if(isValid && isDiscountedValid)
                return Math.Abs(discountedRate - guess) < Math.Abs(rate - guess) ? discountedRate : rate;
            if(isValid)
                return rate;
            return isDiscountedValid ? discountedRate : double.NaN;
        }

        private static double FindRoot(double nper, double pmt, double first, double last, double guess, bool discounted)
        {
            const int maxiter = 100;

            double rate = guess;
            for(int iter = 0; iter < maxiter; iter++)
            {
                double next = rate - NewtonStep(rate, nper, pmt, first, last, discounted);
                if(Math.Abs(next - rate) < Tolerance)
                {
                    // convergence is quadratic, another step makes the rate as accurate as a double can be
                    double refined = next - NewtonStep(next, nper, pmt, first, last, discounted);
                    return Math.Abs(refined - next) < Tolerance ? refined : next;
                }
                rate = next;
            }
            return double.NaN;
        }

        /// <summary>
        /// Whether the function, without discounting, is 0 at a rate above -100%, compared to the size of its terms.
        /// Small steps alone don't show that: where the slope is steep, they are small far from a root, too.
        /// </summary>
        private static bool IsRoot(double rate, double nper, double pmt, double first, double last)
        {
            if(!(rate > -1))
                return false;
            double balance = first * Math.Pow(1 + rate, nper);
            double payments = pmt * (1 + rate) * Annuity(rate, nper - 1);
            double size = Math.Abs(balance) + Math.Abs(payments) + Math.Abs(last);
            // Next to -100%, rounding the rate to a double already changes the terms by more than the tolerance. Without
            // the upper limit, every rate close enough to -100% would pass.
            double rounding = nper * 2.3e-16 / (1 + rate);
            // false if the terms overflow, as the quotient is NaN then
            return Math.Abs(balance + payments + last) / size < Math.Min(Tolerance + rounding, 1e-4);
        }

        /// <summary>
        /// ((1+rate)^nper-1)/rate, as a series if the rate is close to 0, where this is 0/0
        /// </summary>
        private static double Annuity(double rate, double nper)
        {
            if(Math.Abs(rate) < 1e-7)
                return nper + nper * (nper - 1) / 2 * rate * (1 + (nper - 2) / 3 * rate);
            return (Math.Pow(1 + rate, nper) - 1) / rate;
        }

        /// <summary>
        /// The value of the function that the rate is a root of, divided by its derivative.
        /// With <paramref name="discounted"/>, the function is first divided by (1+rate)^nper, discounting it to the present.
        /// </summary>
        private static double NewtonStep(double rate, double nper, double pmt, double first, double last, bool discounted)
        {
            double growth = Math.Pow(1 + rate, nper);
            double growthSlope = nper * Math.Pow(1 + rate, nper - 1);
            double annuity = Annuity(rate, nper - 1);
            double annuitySlope = Math.Abs(rate) < 1e-7
                ? (nper - 1) * (nper - 2) / 2
                : ((nper - 1) * Math.Pow(1 + rate, nper - 2) - annuity) / rate;
            double value = first * growth + pmt * (1 + rate) * annuity + last;
            double slope = first * growthSlope + pmt * (annuity + (1 + rate) * annuitySlope);
            if(discounted)
                slope -= value * nper / (1 + rate);
            // an overflow would make a step of 0, which looks like a root
            return double.IsInfinity(slope) ? double.NaN : value / slope;
        }

        /**
         * Excel does not support infinities and NaNs, rather, it gives a #NUM! error in these cases
         * 
         * @throws EvaluationException (#NUM!) if result is NaN or Infinity
         */
        static void CheckValue(double result)
        {
            if (double.IsNaN(result) || double.IsInfinity(result))
            {
                throw new EvaluationException(ErrorEval.NUM_ERROR);
            }
        }
    }
}

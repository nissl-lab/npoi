/*
 *  ====================================================================
 *    Licensed to the Apache Software Foundation (ASF) under one or more
 *    contributor license agreements.  See the NOTICE file distributed with
 *    this work for Additional information regarding copyright ownership.
 *    The ASF licenses this file to You under the Apache License, Version 2.0
 *    (the "License"); you may not use this file except in compliance with
 *    the License.  You may obtain a copy of the License at
 *
 *        http://www.apache.org/licenses/LICENSE-2.0
 *
 *    Unless required by applicable law or agreed to in writing, software
 *    distributed under the License is distributed on an "AS IS" BASIS,
 *    WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 *    See the License for the specific language governing permissions and
 *    limitations under the License.
 * ====================================================================
 */

namespace NPOI.SS.Formula.Functions
{
    using NPOI.SS.Formula.Eval;

    /// <summary>
    /// Implementation of Excel's IPMT(rate, per, nper, pv, [fv], [type]) function,
    /// which returns the interest portion of the payment for a given period.
    /// </summary>
    public class IPMT : NumericFunction
    {
        protected override double Eval(ValueEval[] args, int srcCellRow, int srcCellCol)
        {
            if (args.Length < 4 || args.Length > 6)
                throw new EvaluationException(ErrorEval.VALUE_INVALID);

            double interestRate = ArgToDouble(args[0], srcCellRow, srcCellCol);
            int period = ArgToInt(args[1], srcCellRow, srcCellCol);
            int numberPayments = ArgToInt(args[2], srcCellRow, srcCellCol);
            double PV = ArgToDouble(args[3], srcCellRow, srcCellCol);
            double FV = args.Length > 4 ? OptionalArgToDouble(args[4], srcCellRow, srcCellCol) : 0;
            int type = args.Length > 5 ? OptionalArgToType(args[5], srcCellRow, srcCellCol) : 0;

            double result = Finance.IPMT(interestRate, period, numberPayments, PV, FV, type);

            CheckValue(result);

            return result;
        }

        internal static double ArgToDouble(ValueEval arg, int srcCellRow, int srcCellCol)
        {
            ValueEval ve = OperandResolver.GetSingleValue(arg, srcCellRow, srcCellCol);
            return OperandResolver.CoerceValueToDouble(ve);
        }

        internal static int ArgToInt(ValueEval arg, int srcCellRow, int srcCellCol)
        {
            ValueEval ve = OperandResolver.GetSingleValue(arg, srcCellRow, srcCellCol);
            return OperandResolver.CoerceValueToInt(ve);
        }

        internal static double OptionalArgToDouble(ValueEval arg, int srcCellRow, int srcCellCol)
        {
            if (arg == MissingArgEval.instance)
            {
                return 0;
            }
            return ArgToDouble(arg, srcCellRow, srcCellCol);
        }

        internal static int OptionalArgToType(ValueEval arg, int srcCellRow, int srcCellCol)
        {
            return OptionalArgToDouble(arg, srcCellRow, srcCellCol) != 0 ? 1 : 0;
        }
    }
}
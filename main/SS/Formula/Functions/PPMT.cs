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
    /// Implementation of Excel's PPMT(rate, per, nper, pv, [fv], [type]) function,
    /// which returns the principal portion of the payment for a given period.
    /// </summary>
    public class PPMT : NumericFunction
    {
        protected override double Eval(ValueEval[] args, int srcCellRow, int srcCellCol)
        {
            if (args.Length < 4 || args.Length > 6)
                throw new EvaluationException(ErrorEval.VALUE_INVALID);

            double interestRate = IPMT.ArgToDouble(args[0], srcCellRow, srcCellCol);
            double period = IPMT.ArgToDouble(args[1], srcCellRow, srcCellCol);
            double numberPayments = IPMT.ArgToDouble(args[2], srcCellRow, srcCellCol);
            double PV = IPMT.ArgToDouble(args[3], srcCellRow, srcCellCol);
            double FV = args.Length > 4 ? IPMT.OptionalArgToDouble(args[4], srcCellRow, srcCellCol) : 0;
            int type = args.Length > 5 ? IPMT.OptionalArgToType(args[5], srcCellRow, srcCellCol) : 0;

            double result = Finance.PPMT(interestRate, period, numberPayments, PV, FV, type);

            CheckValue(result);

            return result;
        }
    }
}
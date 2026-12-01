/*
* Licensed to the Apache Software Foundation (ASF) Under one or more
* contributor license agreements.  See the NOTICE file distributed with
* this work for Additional information regarding copyright ownership.
* The ASF licenses this file to You Under the Apache License, Version 2.0
* (the "License"); you may not use this file except in compliance with
* the License.  You may obtain a copy of the License at
*
*     http://www.apache.org/licenses/LICENSE-2.0
*
* Unless required by applicable law or agreed to in writing, software
* distributed Under the License is distributed on an "AS Is" BASIS,
* WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
* See the License for the specific language governing permissions and
* limitations Under the License.
*/

namespace NPOI.SS.Formula.Eval
{
    using NPOI.Util;
    /**
     * @author Amol S. Deshmukh &lt; amolweb at ya hoo dot com &gt;
     *  
     */
    public class MultiplyEval : TwoOperandNumericOperation
    {
        public override double Evaluate(double d0, double d1)
        {
            try
            {
                decimal dec0 = DecimalConversion.ToDecimal(d0);
                decimal dec1 = DecimalConversion.ToDecimal(d1);

                return DecimalConversion.ToDouble(dec0 * dec1);
            }
            catch (System.OverflowException)
            {
                // Values too large for decimal — fall back to double arithmetic (matches Excel behavior)
                return d0 * d1;
            }
        }
    }
}
/* ====================================================================
   Licensed To the Apache Software Foundation (ASF) under one or more
   contributor license agreements.  See the NOTICE file distributed with
   this work for Additional information regarding copyright ownership.
   The ASF licenses this file To You under the Apache License, Version 2.0
   (the "License"); you may not use this file except in compliance with
   the License.  You may obtain a copy of the License at

       http://www.apache.org/licenses/LICENSE-2.0

   Unless required by applicable law or agreed To in writing, software
   distributed under the License is distributed on an "AS IS" BASIS,
   WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
   See the License for the specific language governing permissions and
   limitations under the License.
==================================================================== */

namespace NPOI.SS.Formula
{

    using System;
    using System.Collections.Generic;
    using System.Reflection;

    using NPOI.SS.Formula.Eval;
    using NPOI.SS.Formula.Functions;
    using NPOI.SS.Formula.PTG;

    /**
     * This class Creates <c>OperationEval</c> instances To help evaluate <c>OperationPtg</c>
     * formula Tokens.
     * 
     * @author Josh Micich
     */
    class OperationEvaluatorFactory
    {
        private static Type[] OPERATION_CONSTRUCTOR_CLASS_ARRAY = new Type[] { typeof(Ptg) };

        private static readonly Dictionary<OperationPtg, Functions.Function> _instancesByPtgClass = InitialiseInstancesMap();

        private OperationEvaluatorFactory()
        {
            // no instances of this class
        }

        private static Dictionary<OperationPtg, Functions.Function> InitialiseInstancesMap()
        {
            Dictionary<OperationPtg, Functions.Function> m = new Dictionary<OperationPtg, Functions.Function>(32);
            Add(m, EqualPtg.instance, RelationalOperationEval.EqualEval);
            Add(m, GreaterEqualPtg.instance, RelationalOperationEval.GreaterEqualEval);
            Add(m, GreaterThanPtg.instance, RelationalOperationEval.GreaterThanEval);
            Add(m, LessEqualPtg.instance, RelationalOperationEval.LessEqualEval);
            Add(m, LessThanPtg.instance, RelationalOperationEval.LessThanEval);
            Add(m, NotEqualPtg.instance, RelationalOperationEval.NotEqualEval);

            Add(m, ConcatPtg.instance, ConcatEval.instance);
            Add(m, AddPtg.instance, TwoOperandNumericOperation.AddEval);
            Add(m, DividePtg.instance, TwoOperandNumericOperation.DivideEval);
            Add(m, MultiplyPtg.instance, TwoOperandNumericOperation.MultiplyEval);
            Add(m, PercentPtg.instance, PercentEval.instance);
            Add(m, PowerPtg.instance, TwoOperandNumericOperation.PowerEval);
            Add(m, SubtractPtg.instance, TwoOperandNumericOperation.SubtractEval);
            Add(m, UnaryMinusPtg.instance, UnaryMinusEval.instance);
            Add(m, UnaryPlusPtg.instance, UnaryPlusEval.instance);
            Add(m, RangePtg.instance, RangeEval.instance);
            Add(m, IntersectionPtg.instance, IntersectionEval.instance);
            return m;
        }

        private static void Add(Dictionary<OperationPtg, Functions.Function> m, OperationPtg ptgKey, Functions.Function instance)
        {
            // make sure ptg has single private constructor because map lookups assume singleton keys
            ConstructorInfo[] cc = ptgKey.GetType().GetConstructors();
            if (cc.Length > 1 || (cc.Length > 0 && !cc[0].IsPrivate))
            {
                throw new Exception("Failed to verify instance ("
                        + ptgKey.GetType().Name + ") is a singleton.");
            }
            m[ptgKey] = instance;
        }


        /**
         * returns the OperationEval concrete impl instance corresponding
         * to the supplied operationPtg
         */
        public static ValueEval Evaluate(OperationPtg ptg, ValueEval[] args,
                OperationEvaluationContext ec)
        {
            if (ptg == null)
            {
                throw new ArgumentException("ptg must not be null");
            }
            _instancesByPtgClass.TryGetValue(ptg, out NPOI.SS.Formula.Functions.Function result);

            FreeRefFunction udfFunc = null;
            if (result == null)
            {
                if (ptg is AbstractFunctionPtg fptg)
                {
                    int functionIndex = fptg.FunctionIndex;
                    switch (functionIndex)
                    {
                        case NPOI.SS.Formula.Function.FunctionMetadataRegistry.FUNCTION_INDEX_INDIRECT:
                            udfFunc = Indirect.instance;
                            break;
                        case NPOI.SS.Formula.Function.FunctionMetadataRegistry.FUNCTION_INDEX_EXTERNAL:
                            udfFunc = UserDefinedFunction.instance;
                            break;
                        default:
                            result = FunctionEval.GetBasicFunction(functionIndex);
                            break;
                    }
                }
            }

            if (result != null)
            {
                if (result is IArrayFunction)
                {
                    IArrayFunction func = (IArrayFunction)result;
                    ValueEval eval = EvaluateArrayFunction(func, args, ec);
                    if (eval != null)
                    {
                        return eval;
                    }
                }

                if(result is Offset offset) {
                    // OFFSET needs the workbook, to know how large a sheet is
                    return offset.Evaluate(args, ec);
                }
                return result.Evaluate(args, ec.RowIndex, (short)ec.ColumnIndex);
            }
            else if (udfFunc != null)
            {
                return udfFunc.Evaluate(args, ec);
            }
            throw new Exception("Unexpected operation ptg class (" + ptg.GetType().Name + ")");
        }
        public static ValueEval EvaluateArrayFunction(IArrayFunction func, ValueEval[] args,
                                       OperationEvaluationContext ec)
        {
            IEvaluationSheet evalSheet = ec.GetWorkbook().GetSheet(ec.SheetIndex);
            IEvaluationCell evalCell = evalSheet.GetCell(ec.RowIndex, ec.ColumnIndex);
            if (evalCell != null)
            {
                if (evalCell.IsPartOfArrayFormulaGroup)
                {
                    // array arguments must be evaluated relative to the function defining range
                    Util.CellRangeAddress ca = evalCell.ArrayFormulaRange;
                    return func.EvaluateArray(args, ca.FirstRow, ca.FirstColumn);
                }
                else if (ec.IsArraymode)
                {
                    return func.EvaluateArray(args, ec.RowIndex, ec.ColumnIndex);
                }
            }
            return null;
        }
    }
}
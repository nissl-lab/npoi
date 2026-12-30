/*
 *  ====================================================================
 *    Licensed to the Apache Software Foundation (ASF) under one or more
 *    contributor license agreements.  See the NOTICE file distributed with
 *    this work for additional information regarding copyright ownership.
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

using NPOI.SS.Formula.Eval;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace NPOI.SS.Formula.Functions
{
    /// <summary>
    /// Base class for SUMIFS() and COUNTIFS() functions, as they share much of the same logic, 
    /// the difference being the source of the totals.
    /// </summary>
    public abstract class Baseifs : FreeRefFunction
    {
        /// <summary>
        /// The most results that arrays of criteria may give: as many as a sheet has rows. It keeps a column and
        /// a row of criteria, which are small themselves, from filling the memory with their combinations.
        /// </summary>
        private static readonly int MaxResultCount = SpreadsheetVersion.EXCEL2007.MaxRows;

        // the predicate for results that a shorter array of criteria has no element for
        private static readonly IMatchPredicate MissingElement = new Countif.ErrorMatcher(ErrorEval.NA.ErrorCode, Countif.CmpOp.OP_NONE);

        /// <summary>
        /// Implementations must be stateless.
        /// return true if there should be a range argument before the criteria pairs
        /// </summary>
        protected abstract bool HasInitialRange { get; }

        protected interface IAggregator
        {
            void AddValue(ValueEval value);
            ValueEval GetResult();
        }

        protected abstract IAggregator CreateAggregator();

        public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
        {
            bool hasInitialRange = HasInitialRange;
            int firstCriteria = hasInitialRange ? 1 : 0;

            if(args.Length < (2 + firstCriteria) || args.Length % 2 != firstCriteria)
            {
                return ErrorEval.VALUE_INVALID;
            }

            try
            {
                AreaEval sumRange = null;
                if(hasInitialRange)
                {
                    sumRange = ConvertRangeArg(args[0]);
                }

                // collect pairs of ranges and criteria
                AreaEval[] ae = new AreaEval[(args.Length - firstCriteria) / 2];
                ValueEval[] criteria = new ValueEval[ae.Length];
                for(int i = firstCriteria, k = 0; i < (args.Length - 1); i += 2, k++)
                {
                    ae[k] = ConvertRangeArg(args[i]);
                    criteria[k] = args[i + 1];
                }

                ValidateCriteriaRanges(sumRange, ae);

                // an array gives one result for each element, a cell range is reduced to a single cell
                int height = 1;
                int width = 1;
                foreach(ValueEval criterion in criteria)
                {
                    if(criterion is CacheAreaEval array)
                    {
                        height = Math.Max(height, array.Height);
                        width = Math.Max(width, array.Width);
                    }
                }

                // a column and a row of criteria are small, but give height * width results
                if((long)height * width > MaxResultCount)
                {
                    return ErrorEval.VALUE_INVALID;
                }

                IMatchPredicate[][] predicates = new IMatchPredicate[criteria.Length][];
                for(int k = 0; k < criteria.Length; k++)
                {
                    predicates[k] = CreatePredicates(criteria[k], ec);
                }

                if(height == 1 && width == 1)
                {
                    return EvaluateElement(sumRange, ae, criteria, predicates, 0, 0);
                }

                ValueEval[] results = new ValueEval[height * width];
                for(int r = 0; r < height; r++)
                {
                    for(int c = 0; c < width; c++)
                    {
                        results[r * width + c] = EvaluateElement(sumRange, ae, criteria, predicates, r, c);
                    }
                }

                return new CacheAreaEval(ec.RowIndex, ec.ColumnIndex, ec.RowIndex + height - 1, ec.ColumnIndex + width - 1, results);
            }
            catch(EvaluationException e)
            {
                return e.GetErrorEval();
            }
        }

        /// <summary>
        /// Create the predicates of one criteria argument: one for each element of an array, otherwise a single one
        /// </summary>
        private static IMatchPredicate[] CreatePredicates(ValueEval criterion, OperationEvaluationContext ec)
        {
            if(criterion is not CacheAreaEval array)
            {
                return [Countif.CreateCriteriaPredicate(criterion, ec.RowIndex, ec.ColumnIndex)];
            }

            IMatchPredicate[] predicates = new IMatchPredicate[array.Height * array.Width];
            for(int i = 0; i < predicates.Length; i++)
            {
                predicates[i] = Countif.CreateCriteriaPredicate(array,
                    array.FirstRow + i / array.Width, array.FirstColumn + i % array.Width);
            }
            return predicates;
        }

        /// <summary>
        /// Get the predicate of one criteria argument for one result. A single value, row or column is used for all
        /// results in that direction. Other results outside the array have no criterion, they are #N/A.
        /// </summary>
        private static IMatchPredicate GetPredicate(ValueEval criterion, IMatchPredicate[] predicates, int row, int column)
        {
            if(criterion is not CacheAreaEval array)
            {
                return predicates[0];
            }

            int r = array.Height == 1 ? 0 : row;
            int c = array.Width == 1 ? 0 : column;
            return r < array.Height && c < array.Width ? predicates[r * array.Width + c] : MissingElement;
        }

        /// <summary>
        /// Evaluate the function for one element of the criteria arrays
        /// </summary>
        /// <param name="sumRange">the range to aggregate, if used</param>
        /// <param name="ranges">criteria ranges</param>
        /// <param name="criteria">criteria arguments, one for each range</param>
        /// <param name="predicates">predicates of the criteria arguments, see <see cref="CreatePredicates"/></param>
        /// <param name="row">relative row of the element</param>
        /// <param name="column">relative column of the element</param>
        /// <returns>the computed value or an <see cref="ErrorEval"/></returns>
        private ValueEval EvaluateElement(AreaEval sumRange, AreaEval[] ranges, ValueEval[] criteria,
            IMatchPredicate[][] predicates, int row, int column)
        {
            try
            {
                IMatchPredicate[] mp = new IMatchPredicate[criteria.Length];
                for(int k = 0; k < criteria.Length; k++)
                {
                    mp[k] = GetPredicate(criteria[k], predicates[k], row, column);
                }

                ValidateCriteria(mp);

                return AggregateMatchingCells(CreateAggregator(), sumRange, ranges, mp);
            }
            catch(EvaluationException e)
            {
                return e.GetErrorEval();
            }
        }

        /// <summary>
        /// Verify that each <c>criteriaRanges</c> argument contains the same number of rows and columns
        /// including the <c>sumRange</c> argument if present
        /// </summary>
        /// <param name="sumRange">if used, it must match the shape of the criteriaRanges</param>
        /// <param name="criteriaRanges">criteriaRanges to check</param>
        /// <exception cref="EvaluationException">throws EvaluationException if the ranges do not match.</exception>
        protected internal static void ValidateCriteriaRanges(AreaEval sumRange, AreaEval[] criteriaRanges)
        {
            int h = criteriaRanges[0].Height;
            int w = criteriaRanges[0].Width;

            if(sumRange != null
                    && (sumRange.Height != h
                    || sumRange.Width != w))
            {
                throw new EvaluationException(ErrorEval.VALUE_INVALID);

            }

            foreach(AreaEval r in criteriaRanges)
            {
                if(r.Height != h ||
                        r.Width != w)
                {
                    throw new EvaluationException(ErrorEval.VALUE_INVALID);
                }
            }
        }

        /// <summary>
        /// Verify that each <c>criteria</c> predicate is valid, i.e. not an error
        /// </summary>
        /// <param name="criteria">criteria to check</param>
        /// <exception cref="EvaluationException">throws EvaluationException if there are criteria which resulted in Errors.</exception>
        protected internal static void ValidateCriteria(IMatchPredicate[] criteria)
        {
            foreach(IMatchPredicate predicate in criteria)
            {
                // check for errors in predicate and return immediately using this error code
                if(predicate is Countif.ErrorMatcher matcher)
                {
                    throw new EvaluationException(
                        ErrorEval.ValueOf(matcher.Value));
                }
            }
        }


        /**
         * @param sumRange  the range to sum, if used (uses 1 for each match if not present)
         * @param ranges  criteria ranges
         * @param predicates  array of predicates, a predicate for each value in <code>ranges</code>
         * @return the computed value
         * @throws EvaluationException if there is an issue with eval
         */
        protected static ValueEval AggregateMatchingCells(IAggregator aggregator, AreaEval sumRange, AreaEval[] ranges, IMatchPredicate[] predicates)
        {
            int height = ranges[0].Height;
            int width = ranges[0].Width;

            for(int r = 0; r < height; r++)
            {
                for(int c = 0; c < width; c++)
                {
                    bool matches = true;
                    for(int i = 0; i < ranges.Length; i++)
                    {
                        AreaEval aeRange = ranges[i];
                        IMatchPredicate mp = predicates[i];

                        if(mp == null || !mp.Matches(aeRange.GetRelativeValue(r, c)))
                        {
                            matches = false;
                            break;
                        }
                    }

                    if(matches)
                    { // aggregate only if all of the corresponding criteria specified are true for that cell.
                        if(sumRange != null)
                        {
                            ValueEval value = sumRange.GetRelativeValue(r, c);
                            if(value is ErrorEval eval)
                            {
                                throw new EvaluationException(eval);
                            }
                            aggregator.AddValue(value);
                        }
                        else
                        {
                            aggregator.AddValue(null);
                        }
                    }
                }
            }

            return aggregator.GetResult();
        }


        protected internal static AreaEval ConvertRangeArg(ValueEval eval)
        {
            if(eval is AreaEval areaEval)
            {
                return areaEval;
            }
            if(eval is RefEval refEval)
            {
                return refEval.Offset(0, 0, 0, 0);
            }
            throw new EvaluationException(ErrorEval.VALUE_INVALID);
        }
    }
}

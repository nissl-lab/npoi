using NPOI.SS.Formula.Atp;
using NPOI.SS.Formula.Eval;
using NPOI.SS.UserModel;
using NPOI.Util;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace NPOI.SS.Formula.Functions
{
    public class Days : FreeRefFunction
    {
        public static Days Instance = new Days();

        private Days() { }

        public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
        {
            return Days.Evaluate(ec.RowIndex, ec.ColumnIndex, args[0], args[1]);
        }
        private static ValueEval Evaluate(int srcRowIndex, int srcColumnIndex, ValueEval arg0, ValueEval arg1)
        {
            double result;
            try
            {
                var d0 = getDate(arg0, srcRowIndex, srcColumnIndex);
                var d1 = getDate(arg1, srcRowIndex, srcColumnIndex);
                result = Evaluate(d0, d1);
            }
            catch(EvaluationException e)
            {
                return e.GetErrorEval();
            }
            return new NumberEval(result);
        }

        private static double Evaluate(DateTime endDate, DateTime startDate)
        {
            return (endDate-startDate).Days;
        }

        private static DateTime getDate(ValueEval eval, int srcRowIndex, int srcColumnIndex)
        {
            ValueEval ve = OperandResolver.GetSingleValue(eval, srcRowIndex, srcColumnIndex);
            if (ve is StringEval se && Double.IsNaN(OperandResolver.ParseDouble(se.StringValue)))
            {
                // Excel does not read text as a date before 1900-01-01
                if (DateTime.TryParse(se.StringValue, out DateTime result) && result.Date >= new DateTime(1900, 1, 1))
                    return result;

                throw new EvaluationException(ErrorEval.VALUE_INVALID);
            }
            return getDate(NumericFunction.SingleOperandEvaluate(ve, srcRowIndex, srcColumnIndex));
        }

        private static DateTime getDate(double date)
        {
            if (Double.IsNaN(date) || date < 0 || date >= DateUtil.MAX_EXCEL_DATE_SERIAL + 1)
            {
                // not a date Excel can work with
                throw new EvaluationException(ErrorEval.NUM_ERROR);
            }
            // DateUtil does not take a time of day on 9999-12-31; DAYS only counts whole days
            DateTime d = DateUtil.GetJavaDate(date > DateUtil.MAX_EXCEL_DATE_SERIAL ? Math.Floor(date) : date, false);
            return d.ToLocalTime();
        }
    }
}

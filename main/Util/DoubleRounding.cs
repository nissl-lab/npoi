// Round(double, int, MidpointRounding) is ported from dotnet/runtime
// (src/libraries/System.Private.CoreLib/src/System/Math.cs, release/10.0).
// Copyright (c) .NET Foundation and Contributors. Licensed under the MIT license:
// https://github.com/dotnet/runtime/blob/main/LICENSE.TXT

using System;

namespace NPOI.Util
{
    /// <summary>
    /// Rounds a double to a number of decimal places exactly as .NET 10 and .NET Framework do, on any runtime: scale by
    /// a power of ten, round to an integer, and scale back. .NET 11 rounds the exact binary value instead, so
    /// <c>PERCENTRANK({1,2,3,4,5,6,7,8,9},7.65,4)</c> becomes 0.8313 instead of 0.8312 and the General format shows
    /// 31563.824685 as 31563.82468 instead of 31563.82469.
    /// </summary>
    /// <remarks>
    /// Only the overloads that take a digit count changed in .NET 11; <c>Math.Round(double)</c> and
    /// <c>Math.Round(double, MidpointRounding)</c> did not, so this uses them for the integer step.
    /// </remarks>
    internal static class DoubleRounding
    {
        private const int MaxRoundingDigits = 15;

        // At or above this magnitude a double has no fractional digits worth rounding, and .NET 10 returns it unchanged.
        private const double RoundLimit = 1e16;

        private static readonly double[] PowersOfTen =
        {
            1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15,
        };

        public static double Round(double value, int digits)
        {
            return Round(value, digits, MidpointRounding.ToEven);
        }

        public static double Round(double value, int digits, MidpointRounding mode)
        {
            // .NET 10 rejects more than 15 digits; .NET 11 accepts any non-negative count.
            if ((uint)digits > MaxRoundingDigits)
            {
                throw new ArgumentOutOfRangeException(nameof(digits), "Rounding digits must be between 0 and 15, inclusive.");
            }

            if (Math.Abs(value) < RoundLimit)
            {
                double power10 = PowersOfTen[digits];
                value = Math.Round(value * power10, mode) / power10;
            }

            return value;
        }
    }
}

// VarDecFromR8, VarDecFromR4 and VarR8FromDec are ported from dotnet/runtime
// (src/libraries/System.Private.CoreLib/src/System/Decimal.DecCalc.cs, release/10.0).
// Copyright (c) .NET Foundation and Contributors. Licensed under the MIT license:
// https://github.com/dotnet/runtime/blob/main/LICENSE.TXT

using System;

namespace NPOI.Util
{
    /// <summary>
    /// Converts between <c>decimal</c> and <c>double</c>/<c>float</c> exactly as .NET 10 and .NET Framework do, on any runtime.
    /// The formula evaluator relies on that behaviour to mimic Excel's 15-digit arithmetic: .NET 10 rounds a double to
    /// 15 significant digits on the way into <c>decimal</c> (a float to 7), and divides by a double power of ten on the
    /// way out. .NET 11 converts exactly in both directions, so <c>ROUND(0.15+0.85*0.25,3)</c> becomes 0.362 instead of
    /// Excel's 0.363 and <c>0.1+0.2</c> becomes 0.30000000000000004.
    /// </summary>
    /// <remarks>
    /// Ports of <c>VarDecFromR8</c>, <c>VarDecFromR4</c> and <c>VarR8FromDec</c> from .NET 10's
    /// <c>System.Decimal.DecCalc</c>. The double arithmetic, including the power-of-ten table, decides the last
    /// digit or bit, so it must not be replaced with decimal arithmetic or string formatting.
    /// </remarks>
    internal static class DecimalConversion
    {
        private const int MaxDecimalScale = 28;

        // 2^64, as .NET 10 spells it in VarR8FromDec.
        private const double TwoToThe64 = 1.8446744073709552e+019;
        private const int DoubleExponentBias = 1022;
        private const int FloatExponentBias = 126;
        private const int MinBinaryExponent = -94;
        private const int MaxBinaryExponent = 96;

        // log10(2) * 2^16, to estimate the decimal exponent from the binary one with integer arithmetic.
        private const int Log10Of2Scaled = 19728;

        // Literals, not double.Parse: .NET Framework's parser is not correctly rounded, the compiler is.
        private static readonly double[] DoublePowersOfTen =
        {
            1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9,
            1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18, 1e19,
            1e20, 1e21, 1e22, 1e23, 1e24, 1e25, 1e26, 1e27, 1e28,
        };

        public static decimal ToDecimal(double value)
        {
            int binaryExponent = (int)((BitConverter.DoubleToInt64Bits(value) >> 52) & 0x7FF) - DoubleExponentBias;
            return ConvertLikeNet10(value, binaryExponent, 15);
        }

        // Not an overload of ToDecimal: C# prefers int/long -> float over -> double, so an integer argument would
        // silently take this 7-digit path.
        public static decimal SingleToDecimal(float value)
        {
            int bits = BitConverter.ToInt32(BitConverter.GetBytes(value), 0);
            int binaryExponent = ((bits >> 23) & 0xFF) - FloatExponentBias;
            return ConvertLikeNet10(value, binaryExponent, 7);
        }

        public static double ToDouble(decimal value)
        {
#if NET5_0_OR_GREATER
            Span<int> bits = stackalloc int[4];
            decimal.GetBits(value, bits);
#else
            int[] bits = decimal.GetBits(value);
#endif
            ulong low64 = (uint)bits[0] | ((ulong)(uint)bits[1] << 32);
            int scale = (bits[3] >> 16) & 0xFF;
            double result = ((double)low64 + (double)(uint)bits[2] * TwoToThe64) / DoublePowersOfTen[scale];

            // The sign bit, not value < 0, so -0m gives -0.0.
            return bits[3] < 0 ? -result : result;
        }

        private static decimal ConvertLikeNet10(double value, int binaryExponent, int significantDigits)
        {
            if (binaryExponent < MinBinaryExponent)
            {
                return 0m;
            }

            // Also catches NaN and the infinities, whose exponent field is all ones.
            if (binaryExponent > MaxBinaryExponent)
            {
                throw new OverflowException("Value was either too large or too small for a Decimal.");
            }

            bool isNegative = value < 0;
            double scaled = Math.Abs(value);
            double maxMantissa = DoublePowersOfTen[significantDigits];
            double minMantissa = DoublePowersOfTen[significantDigits - 1];

            int power = significantDigits - 1 - ((binaryExponent * Log10Of2Scaled) >> 16);
            if (power >= 0)
            {
                power = Math.Min(power, MaxDecimalScale);
                scaled *= DoublePowersOfTen[power];
            }
            else if (power != -1 || scaled >= maxMantissa)
            {
                scaled /= DoublePowersOfTen[-power];
            }
            else
            {
                power = 0;
            }

            if (scaled < minMantissa && power < MaxDecimalScale)
            {
                scaled *= 10;
                power++;
            }

            ulong mantissa = (ulong)(long)Math.Round(scaled, MidpointRounding.ToEven);
            if (mantissa == 0)
            {
                return 0m;
            }

            decimal result;
            if (power < 0)
            {
                // Throws OverflowException past decimal's 96-bit range, as .NET 10 did.
                result = mantissa * PowerOfTen(-power);
            }
            else
            {
                int removableZeros = Math.Min(power, significantDigits - 1);
                while (removableZeros > 0 && mantissa % 10 == 0)
                {
                    mantissa /= 10;
                    power--;
                    removableZeros--;
                }

                result = new decimal((int)(uint)mantissa, (int)(uint)(mantissa >> 32), 0, false, (byte)power);
            }

            return isNegative ? -result : result;
        }

        private static decimal PowerOfTen(int exponent)
        {
            decimal result = 1m;
            for (int i = 0; i < exponent; i++)
            {
                result *= 10m;
            }

            return result;
        }
    }
}

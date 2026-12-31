using System;
using System.Globalization;
using NPOI.Util;
using NUnit.Framework;

namespace TestCases.Util
{
    /// <summary>
    /// The expected values are what .NET 10 and .NET Framework produce. .NET 11 converts exactly, so a plain cast gives a
    /// different answer for every one of them; these tests hold the formula evaluator to the old behaviour on any runtime.
    /// </summary>
    [TestFixture]
    public class TestDecimalConversion
    {
        private static string Text(decimal value) => value.ToString(CultureInfo.InvariantCulture);

        private static string Text(double value) => value.ToString("R", CultureInfo.InvariantCulture);

        [TestCase(0.1, "0.1")]
        [TestCase(861.1, "861.1")]
        [TestCase(15217045.75027406, "15217045.7502741")]
        [TestCase(-0.2697262776874594, "-0.269726277687459")]
        [TestCase(0.15 + 0.85 * 0.25, "0.3625")]
        [TestCase(1e-30, "0")]
        public void ToDecimal_Double_RoundsTo15SignificantDigits(double value, string expected)
        {
            Assert.That(Text(DecimalConversion.ToDecimal(value)), Is.EqualTo(expected));
        }

        [TestCase(861.1f, "861.1")]
        [TestCase(14.15f, "14.15")]
        [TestCase(-0.26972628f, "-0.2697263")]
        public void SingleToDecimal_RoundsTo7SignificantDigits(float value, string expected)
        {
            Assert.That(Text(DecimalConversion.SingleToDecimal(value)), Is.EqualTo(expected));
        }

        [TestCase(double.NaN)]
        [TestCase(double.PositiveInfinity)]
        [TestCase(1e29)]
        public void ToDecimal_OutOfRange_Throws(double value)
        {
            Assert.Throws<OverflowException>(() => DecimalConversion.ToDecimal(value));
        }

        // Compared as doubles, not "R" text: .NET Framework's "R" is not the shortest round-trip form.
        [TestCase("0.0426792132504448170998", 0.04267921325044481)] // .NET 11 cast: 0.04267921325044482
        [TestCase("-99829.51646892727118255", -99829.51646892728)] // -99829.51646892726
        [TestCase("0.3625", 0.3625)]
        public void ToDouble_DividesByADoublePowerOfTen(string value, double expected)
        {
            decimal input = decimal.Parse(value, CultureInfo.InvariantCulture);
            Assert.That(DecimalConversion.ToDouble(input), Is.EqualTo(expected));
        }

        [Test]
        public void ToDouble_NegativeZero_KeepsTheSign()
        {
            double result = DecimalConversion.ToDouble(new decimal(0, 0, 0, true, 2));
            Assert.That(BitConverter.DoubleToInt64Bits(result), Is.EqualTo(BitConverter.DoubleToInt64Bits(-0.0)));
        }

        /// <summary>
        /// Guards the port itself: on a runtime whose casts still behave the old way, the helper must agree with them
        /// bit for bit, including the scale of the decimal.
        /// </summary>
        [Test]
        public void Conversions_MatchTheRuntimeCasts_OnRuntimesBeforeNet11()
        {
            if (Environment.Version.Major >= 11)
            {
                Assert.Ignore("From .NET 11 the runtime casts are exact, which is the behaviour this helper replaces.");
            }

            var random = new Random(20261201);
            var bytes = new byte[8];
            for (int i = 0; i < 200_000; i++)
            {
                random.NextBytes(bytes);
                double raw = BitConverter.ToDouble(bytes, 0);
                double value = i % 2 == 0 ? raw : (random.NextDouble() - 0.5) * Math.Pow(10, random.Next(-12, 20));
                if (double.IsNaN(value) || double.IsInfinity(value) || Math.Abs(value) >= 7.9e28)
                {
                    continue;
                }

                Assert.That(Text(DecimalConversion.ToDecimal(value)), Is.EqualTo(Text((decimal)value)), Text(value));

                float single = (float)value;
                if (!float.IsInfinity(single))
                {
                    Assert.That(Text(DecimalConversion.SingleToDecimal(single)), Is.EqualTo(Text((decimal)single)), Text(single));
                }

                random.NextBytes(bytes);
                decimal m = new decimal(BitConverter.ToInt32(bytes, 0), BitConverter.ToInt32(bytes, 4), random.Next(int.MinValue, int.MaxValue), random.Next(2) == 0, (byte)random.Next(0, 29));
                Assert.That(BitConverter.DoubleToInt64Bits(DecimalConversion.ToDouble(m)), Is.EqualTo(BitConverter.DoubleToInt64Bits((double)m)), Text(m));
            }
        }
    }
}

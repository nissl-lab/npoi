using System;
using NPOI.Util;
using NUnit.Framework;

namespace TestCases.Util
{
    /// <summary>
    /// The expected values are what .NET 10 and .NET Framework return from <c>Math.Round(double, digits, mode)</c>.
    /// .NET 11 rounds the exact binary value instead, so these hold the helper to the old behaviour on any runtime.
    /// </summary>
    [TestFixture]
    public class TestDoubleRounding
    {
        [TestCase(655.925, 2, MidpointRounding.AwayFromZero, 655.93)] // .NET 11: 655.92
        [TestCase(31563.824685, 5, MidpointRounding.AwayFromZero, 31563.82469)] // 31563.82468
        [TestCase(2.675, 2, MidpointRounding.ToEven, 2.68)] // 2.67
        [TestCase(-655.925, 2, MidpointRounding.AwayFromZero, -655.93)] // -655.92
        [TestCase(1.5, 0, MidpointRounding.ToEven, 2.0)]
        public void Round_ScalesByAPowerOfTen(double value, int digits, MidpointRounding mode, double expected)
        {
            Assert.That(DoubleRounding.Round(value, digits, mode), Is.EqualTo(expected));
        }

        [Test]
        public void Round_WithoutAMode_RoundsToEven()
        {
            // 0.125 is exact in binary, so the scaled value is a true midpoint: ToEven gives 0.12, AwayFromZero 0.13.
            Assert.That(DoubleRounding.Round(0.125, 2), Is.EqualTo(0.12));
        }

        [TestCase(1e16 + 2)]
        [TestCase(double.NaN)]
        [TestCase(double.PositiveInfinity)]
        public void Round_AtOrBeyondTheRoundingLimit_ReturnsTheValue(double value)
        {
            Assert.That(DoubleRounding.Round(value, 2), Is.EqualTo(value));
        }

        [TestCase(-1)]
        [TestCase(16)]
        public void Round_DigitsOutsideZeroToFifteen_Throws(int digits)
        {
            Assert.Throws<ArgumentOutOfRangeException>(() => DoubleRounding.Round(1.5, digits));
        }

        /// <summary>
        /// Guards the port itself: on a runtime whose <c>Math.Round</c> still scales by a power of ten, the helper must
        /// agree with it bit for bit.
        /// </summary>
        [Test]
        public void Round_MatchesTheRuntime_OnRuntimesBeforeNet11()
        {
            if (Environment.Version.Major >= 11)
            {
                Assert.Ignore("From .NET 11 Math.Round(double, digits) rounds the exact value, which is the behaviour this helper replaces.");
            }

            var random = new Random(20261202);
            var bytes = new byte[8];
            for (int i = 0; i < 200_000; i++)
            {
                double value;
                if (i % 2 == 0)
                {
                    random.NextBytes(bytes);
                    value = BitConverter.ToDouble(bytes, 0);
                }
                else
                {
                    // Short decimals with a trailing 5, where the two algorithms disagree most often.
                    value = (random.Next(-1_000_000, 1_000_000) * 10 + 5) / Math.Pow(10, random.Next(1, 12));
                }

                int digits = random.Next(0, 16);
                foreach (MidpointRounding mode in new[] { MidpointRounding.ToEven, MidpointRounding.AwayFromZero })
                {
                    double expected = Math.Round(value, digits, mode);
                    double actual = DoubleRounding.Round(value, digits, mode);
                    Assert.That(BitConverter.DoubleToInt64Bits(actual), Is.EqualTo(BitConverter.DoubleToInt64Bits(expected)),
                        $"Math.Round({value:R}, {digits}, {mode})");
                }
            }
        }
    }
}

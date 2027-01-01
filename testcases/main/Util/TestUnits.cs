using NPOI.Util;
using NUnit.Framework;

namespace TestCases.Util
{
    [TestFixture]
    public class TestUnits
    {
        private const double FixedPointScale = 65536d;

        [TestCase(1.5, 98304)]
        [TestCase(-1.5, -98304)]
        [TestCase(-0.25, -16384)]
        [TestCase(0, 0)]
        [TestCase(2, 131072)]
        [TestCase(-2, -131072)]
        [TestCase(1d - 0.25d / FixedPointScale, 65536)]
        [TestCase(-1d + 0.25d / FixedPointScale, -65536)]
        [TestCase(0.5d / FixedPointScale, 0)]
        [TestCase(-0.5d / FixedPointScale, 0)]
        [TestCase(1.5d / FixedPointScale, 2)]
        [TestCase(-1.5d / FixedPointScale, -2)]
        [TestCase(1d - 0.5d / FixedPointScale, 65536)]
        [TestCase(-1d + 0.5d / FixedPointScale, -65536)]
        [TestCase(int.MinValue / FixedPointScale, int.MinValue)]
        [TestCase((int.MinValue + 1d) / FixedPointScale, int.MinValue + 1)]
        [TestCase(int.MaxValue / FixedPointScale, int.MaxValue)]
        [TestCase((int.MinValue - 0.5d) / FixedPointScale, int.MinValue)]
        [TestCase((int.MaxValue + 0.25d) / FixedPointScale, int.MaxValue)]
        [TestCase((int.MaxValue - 0.5d) / FixedPointScale, int.MaxValue - 1)]
        public void DoubleToFixedPoint_RoundsToSignedFixedPoint(double value, int expected)
        {
            int fixedPoint = Units.DoubleToFixedPoint(value);

            Assert.That(fixedPoint, Is.EqualTo(expected));
            Assert.That(Units.FixedPointToDecimal(fixedPoint), Is.EqualTo(expected / FixedPointScale));
        }
    }
}

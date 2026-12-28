using AccessCodeLib.AccUnit.Interfaces;
using NUnit.Framework;

namespace AccessCodeLib.AccUnit.Assertions.Tests
{
    public class InteropConstraintTests
    {
        [SetUp]
        public void Setup()
        {
            // Is.All
            // Is.EquivalentTo
            // Is.InRange

        }

        [Test]
        [TestCase(1, 1, true)]
        [TestCase(0, 0, true)]
        [TestCase(-1, -1, true)]
        [TestCase(1, 0, false)]
        [TestCase("abc", "abc", true)]
        [TestCase("abc", "xyz", false)]
        [TestCase("", "", true)]
        [TestCase("abc", "", false)]
        [TestCase(null, null, true)]
        [TestCase(1, null, false)]
        [TestCase(null, 1, false)]
        public void EqualTest(object actual, object expected, bool expectedResult)
        {
            var testCollector = new InteropTestCollector();
            var assert = new AccUnit.Interop.Assert
            {
                MatchResultCollector = testCollector
            };
            var Iz = new AccUnit.Interop.ConstraintBuilder();
            assert.That(actual, Iz.EqualTo(expected));
            var result = testCollector.Result;

            Assert.That(result.Match, Is.EqualTo(expectedResult), result.Text);
        }

        [Test]
        [TestCase("abc", "", StringCompareMode.TextCompare, false)]
        [TestCase("abc", "Abc", StringCompareMode.TextCompare, true)]
        [TestCase("abc", "Abc", StringCompareMode.BinaryCompare, false)]
        [TestCase("abc", "abc", StringCompareMode.TextCompare, true)]
        public void EqualTest_StringCompare(string actual, string expected, StringCompareMode ComparerMethod, bool expectedResult)
        {
            var testCollector = new InteropTestCollector();
            var assert = new AccUnit.Interop.Assert
            {
                MatchResultCollector = testCollector
            };
            var Iz = new AccUnit.Interop.ConstraintBuilder();
            assert.That(actual, Iz.StringCompare(ComparerMethod).EqualTo(expected));
            var result = testCollector.Result;

            Assert.That(result.Match, Is.EqualTo(expectedResult), result.Text);
        }

        [Test]
        [TestCase(null, "", StringCompareMode.BinaryCompare, false)]
        [TestCase(null, "", StringCompareMode.BinaryCompare | StringCompareMode.vbNullStringEqualEmptyString, true)]
        [TestCase("", null, StringCompareMode.BinaryCompare, false)]
        [TestCase("", null, StringCompareMode.BinaryCompare | StringCompareMode.vbNullStringEqualEmptyString, true)]
        [TestCase(null, null, StringCompareMode.BinaryCompare, true)]
        [TestCase(null, null, StringCompareMode.BinaryCompare | StringCompareMode.vbNullStringEqualEmptyString, true)]
        [TestCase(null, "abc", StringCompareMode.BinaryCompare | StringCompareMode.vbNullStringEqualEmptyString, false)]
        [TestCase(null, "", StringCompareMode.TextCompare | StringCompareMode.vbNullStringEqualEmptyString, true)]
        public void EqualTest_StringCompare_VbNullString(string actual, string expected, StringCompareMode ComparerMethod, bool expectedResult)
        {
            var testCollector = new InteropTestCollector();
            var assert = new AccUnit.Interop.Assert
            {
                MatchResultCollector = testCollector
            };
            var Iz = new AccUnit.Interop.ConstraintBuilder();
            assert.That(actual, Iz.StringCompare(ComparerMethod).EqualTo(expected));
            var result = testCollector.Result;

            Assert.That(result.Match, Is.EqualTo(expectedResult), result.Text);
        }

        [Test]
        [TestCase(true, true)]
        [TestCase(false, false)]
        [TestCase(null, false)]
        public void TrueTest(object actual, bool expectedResult)
        {
            AssertInteropConstraint(actual, new AccUnit.Interop.ConstraintBuilder().True, expectedResult);
        }

        [Test]
        [TestCase(false, true)]
        [TestCase(true, false)]
        [TestCase(null, false)]
        public void FalseTest(object actual, bool expectedResult)
        {
            AssertInteropConstraint(actual, new AccUnit.Interop.ConstraintBuilder().False, expectedResult);
        }

        [Test]
        [TestCase(true, false)]
        [TestCase(false, true)]
        public void NotTrueTest(object actual, bool expectedResult)
        {
            AssertInteropConstraint(actual, new AccUnit.Interop.ConstraintBuilder().Not.True, expectedResult);
        }

        [Test]
        [TestCase(false, false)]
        [TestCase(true, true)]
        public void NotFalseTest(object actual, bool expectedResult)
        {
            AssertInteropConstraint(actual, new AccUnit.Interop.ConstraintBuilder().Not.False, expectedResult);
        }

        private static void AssertInteropConstraint(object actual, AccUnit.Interop.IConstraintBuilder constraint, bool expectedResult)
        {
            var testCollector = new InteropTestCollector();
            var assert = new AccUnit.Interop.Assert
            {
                MatchResultCollector = testCollector
            };
            assert.That(actual, constraint);
            var result = testCollector.Result;

            Assert.That(result.Match, Is.EqualTo(expectedResult), result.Text);
        }
    }
}

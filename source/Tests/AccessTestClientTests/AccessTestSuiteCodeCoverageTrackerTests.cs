using AccessCodeLib.AccUnit.CodeCoverage;
using AccessCodeLib.AccUnit.Interfaces;
using NUnit.Framework;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;

namespace AccessCodeLib.AccUnit.AccessTestClientTests
{
    internal class AccessTestSuiteCodeCoverageTrackerTests
    {
        private class TestableAccessTestSuite : Interop.AccessTestSuite
        {
            public TestableAccessTestSuite() : base(null, null, null, null)
            {
            }

            public void Trace(string text)
            {
                RaiseTraceMessage(text);
            }
        }

        [Test]
        public void CodeCoverageTracker_SetViaInteropInterface_IsPassedToTraceMessageEvent()
        {
            ICodeCoverageTracker received = null;
            var tracker = new Interop.CodeCoverageTracker();
            using (var suite = new TestableAccessTestSuite())
            {
                suite.CodeCoverageTracker = tracker;
                suite.TestTraceMessage += (message, codeCoverageTracker) => received = codeCoverageTracker;

                suite.Trace("Total");
            }

            Assert.That(received, Is.SameAs(tracker));
        }

        [Test]
        public void VBATestSuiteRun_WithCodeCoverageTracker_PassesTrackerToSummaryTraceAndDetachesItAfterwards()
        {
            const string summaryText = "Total  : 0";
            ICodeCoverageTracker trackerOfSummaryTrace = null;
            ICodeCoverageTracker trackerAtSuiteFinished = null;
            var tracker = new Interop.CodeCoverageTracker();
            using (var suite = new VBATestSuite(null, null, new EmptyTestRunner(), new FixedTestSummaryFormatter(summaryText)))
            {
                suite.CodeCoverageTracker = tracker;
                suite.TestTraceMessage += (message, codeCoverageTracker) =>
                {
                    if (message == summaryText) trackerOfSummaryTrace = codeCoverageTracker;
                };
                suite.TestSuiteFinished += summary => trackerAtSuiteFinished = suite.CodeCoverageTracker;

                suite.Run();

                Assert.That(trackerOfSummaryTrace, Is.SameAs(tracker), "summary trace message");
                Assert.That(trackerAtSuiteFinished, Is.SameAs(tracker), "TestSuiteFinished");
                Assert.That(suite.CodeCoverageTracker, Is.Null, "after Run");
            }
        }

        private class EmptyTestRunner : ITestRunner
        {
            public event TestSuiteStartedEventHandler TestSuiteStarted { add { } remove { } }
            public event TestSuiteFinishedEventHandler TestSuiteFinished { add { } remove { } }
            public event TestFixtureStartedEventHandler TestFixtureStarted { add { } remove { } }
            public event FinishedEventHandler TestFixtureFinished { add { } remove { } }
            public event TestStartedEventHandler TestStarted { add { } remove { } }
            public event FinishedEventHandler TestFinished { add { } remove { } }

            public ITestResult Run(ITestSuite testSuite, ITestResultCollector testResultCollector, IEnumerable<string> methodFilter = null, IEnumerable<ITestItemTag> filterTags = null) { return null; }
            public ITestResult Run(ITestFixture testFixture, ITestResultCollector testResultCollector, IEnumerable<string> methodFilter = null, IEnumerable<ITestItemTag> filterTags = null) { return null; }
            public ITestResult Run(ITest test, IEnumerable<ITestItemTag> filterTags) { return null; }
        }

        private class FixedTestSummaryFormatter : ITestSummaryFormatter
        {
            private readonly string _summaryText;

            public FixedTestSummaryFormatter(string summaryText)
            {
                _summaryText = summaryText;
            }

            public int SeparatorMaxLength { get; set; }
            public char SeparatorChar { get; set; }
            public int TestFixtureFinishedSeparatorLength { get; set; }
            public int TestCaseResultStartPos { get; set; }

            public string GetTestSummaryText(ITestSummary summary) { return _summaryText; }
            public string GetTestCaseFinishedText(ITestResult result) { return string.Empty; }
            public string GetTestFixtureFinishedText(ITestResult result) { return string.Empty; }
            public string GetTestFixtureStartedText(ITestFixture fixture) { return string.Empty; }
            public string GetTestSuiteStartedText(ITestSuite suite) { return string.Empty; }
            public string GetTestSuiteFinishedText(ITestResult summary) { return string.Empty; }
        }

        [Test]
        public void CodeCoverageTracker_NotSet_ReturnsNull()
        {
            using (var suite = new TestableAccessTestSuite())
            {
                Assert.That(((Interop.IAccessTestSuite)suite).CodeCoverageTracker, Is.Null);
            }
        }

        [Test]
        public void IAccessTestSuite_CodeCoverageTracker_IsComVisible()
        {
            var property = typeof(Interop.IAccessTestSuite).GetProperty(nameof(Interop.IAccessTestSuite.CodeCoverageTracker),
                BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly);

            Assert.That(property, Is.Not.Null, "Property must be declared on IAccessTestSuite");
            Assert.That(property.CanRead && property.CanWrite, Is.True);
            Assert.That(property.GetCustomAttributes(typeof(ComVisibleAttribute), true)
                .Cast<ComVisibleAttribute>().Any(a => !a.Value), Is.False);
        }
    }
}

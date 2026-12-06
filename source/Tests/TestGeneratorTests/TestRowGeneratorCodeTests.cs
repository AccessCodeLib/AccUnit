using AccessCodeLib.AccUnit;
using AccessCodeLib.AccUnit.Interfaces;
using NUnit.Framework;
using System.Collections.Generic;

namespace TestGeneratorTests
{
    public class TestRowGeneratorCodeTests
    {
        [Test]
        public void Compile_SeveralProcedures_EachProcedureInsertsOwnRows()
        {
            var rowCode = TestRowGeneratorCode.Compile(new Dictionary<string, string>
            {
                { "FirstTest", "TestManager.AddRow(1, 2)\r\n" },
                { "SecondTest", "TestManager.AddRow(\"a\", 3)\r\nTestManager.AddRow(\"b\", 4)\r\n" }
            });
            var firstHost = new RowCollectingHost();
            var secondHost = new RowCollectingHost();

            rowCode.InsertTestData("FirstTest", firstHost);
            rowCode.InsertTestData("SecondTest", secondHost);

            Assert.That(firstHost.Rows, Has.Count.EqualTo(1));
            Assert.That(firstHost.Rows[0], Is.EqualTo(new object[] { 1, 2 }));
            Assert.That(secondHost.Rows, Has.Count.EqualTo(2));
            Assert.That(secondHost.Rows[1], Is.EqualTo(new object[] { "b", 4 }));
        }

        [Test]
        public void ContainsProcedure_NameInOtherCase_ReturnsTrue()
        {
            var rowCode = TestRowGeneratorCode.Compile(new Dictionary<string, string>
            {
                { "FirstTest", "TestManager.AddRow(1, 2)\r\n" }
            });

            Assert.That(rowCode.ContainsProcedure("firsttest"), Is.True);
            Assert.That(rowCode.ContainsProcedure("OtherTest"), Is.False);
        }

        [Test]
        public void Compile_NoProcedures_ContainsNoProcedure()
        {
            var rowCode = TestRowGeneratorCode.Compile(new Dictionary<string, string>());

            Assert.That(rowCode.ContainsProcedure("AnyTest"), Is.False);
        }

        [Test]
        public void Compile_InvalidRowCode_ThrowsCouldNotCompileException()
        {
            var rowCodeByProcedure = new Dictionary<string, string>
            {
                { "FirstTest", "TestManager.AddRow(1, \r\n" }
            };

            Assert.Throws<CouldNotCompileDynamicTestRowGeneratorException>(() => TestRowGeneratorCode.Compile(rowCodeByProcedure));
        }

        public class RowCollectingHost
        {
            public List<object[]> Rows { get; } = new List<object[]>();

            public ITestRow AddRow(params object[] args)
            {
                Rows.Add(args);
                return new TestRow(args);
            }
        }
    }
}

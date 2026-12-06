using AccessCodeLib.Common.VBIDETools.Integration;
using NUnit.Framework;
using System;
using System.Runtime.InteropServices;

namespace AccessCodeLib.Common.VBIDETools.Tests
{
    [TestFixture]
    public class HostLookupTests
    {
        [TestCase(null, false, ExpectedResult = false, Description = "unknown document: keep active project")]
        [TestCase("", false, ExpectedResult = false, Description = "unknown document: keep active project")]
        [TestCase(@"C:\Test\a.xlsm", true, ExpectedResult = false, Description = "active project matches: keep it")]
        [TestCase(@"C:\Test\a.xlsm", false, ExpectedResult = true, Description = "active project does not match: look up")]
        public bool IsProjectLookupRequired_ReturnsExpected(string fullName, bool activeProjectMatches)
        {
            return OfficeApplicationHelper.IsProjectLookupRequired(fullName, _ => activeProjectMatches);
        }

        [Test]
        public void IsProjectLookupRequired_EmptyName_DoesNotEvaluateMatch()
        {
            var evaluated = false;

            OfficeApplicationHelper.IsProjectLookupRequired(string.Empty, _ => evaluated = true);

            Assert.That(evaluated, Is.False);
        }

        [Test]
        public void FindProgIdFromFirstReadableProject_LockedProjectFirst_UsesNextReadableProject()
        {
            var readers = new Func<string>[]
            {
                () => throw new COMException("Project is locked"),
                () => "Access"
            };

            var progID = HostApplicationTools.FindProgIdFromFirstReadableProject(readers);

            Assert.That(progID, Is.EqualTo("Access.Application"));
        }

        [Test]
        public void FindProgIdFromFirstReadableProject_ReadableProjectFirst_DoesNotReadFurtherProjects()
        {
            var furtherProjectRead = false;
            var readers = new Func<string>[]
            {
                () => "Access",
                () => { furtherProjectRead = true; return "Excel"; }
            };

            var progID = HostApplicationTools.FindProgIdFromFirstReadableProject(readers);

            Assert.That(progID, Is.EqualTo("Access.Application"));
            Assert.That(furtherProjectRead, Is.False);
        }

        [Test]
        public void FindProgIdFromFirstReadableProject_NoReadableProject_ReturnsNull()
        {
            var readers = new Func<string>[]
            {
                () => throw new COMException("Project is locked"),
                () => throw new NullReferenceException(),
                () => string.Empty
            };

            var progID = HostApplicationTools.FindProgIdFromFirstReadableProject(readers);

            Assert.That(progID, Is.Null);
        }

        [Test]
        public void GetOfficeComObjectByProgIDAndVBE_ProgIdNotRegistered_ReturnsNullInsteadOfThrowing()
        {
            // not "Access.Application" => the VBE is not touched; Marshal.GetActiveObject throws for an unknown ProgID
            object result = null;

            Assert.DoesNotThrow(() => result = ComTools.GetOfficeComObjectByProgIDAndVBE("AccUnit.NotRegistered.Application", null));

            Assert.That(result, Is.Null);
        }
    }
}

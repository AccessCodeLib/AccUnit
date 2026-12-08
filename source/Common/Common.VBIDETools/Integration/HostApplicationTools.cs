using AccessCodeLib.Common.Tools.Logging;
using Microsoft.Vbe.Interop;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;

namespace AccessCodeLib.Common.VBIDETools.Integration
{
    public static class HostApplicationTools
    {
        const string AccessApplicationProgID = "Access.Application";

        public static object FindHostApplicationFromVBE(VBE vbe, out bool isAccessApplication)
        {
            using (new BlockLogger())
            {
                var progID = FindApplicationProgIdFromVBE(vbe);
                if (string.IsNullOrEmpty(progID))
                {
                    isAccessApplication = false;
                    return null;
                }
                isAccessApplication = progID.Equals(AccessApplicationProgID, StringComparison.CurrentCultureIgnoreCase);
                try
                {
                    return ComTools.GetOfficeComObjectByProgIDAndVBE(progID, vbe);
                }
                catch (Exception ex)
                {
                    Logger.Log(ex);
                    return null;
                }
            }
        }

        private static string FindApplicationProgIdFromVBE(VBE vbe)
        {
            using (new BlockLogger())
            {
                // Not only the active project: it can be a locked library (e.g. an .accde add-in) whose
                // references cannot be read. All projects of one VBE belong to the same host application.
                var hostReferenceNameReaders = vbe.VBProjects.Cast<VBProject>()
                                                  .Select(vbProject => (Func<string>)(() => GetHostReferenceName(vbProject)));
                var progID = FindProgIdFromFirstReadableProject(hostReferenceNameReaders);
                if (progID != null)
                {
                    Logger.Log($"Found ProgID in the project references: \"{progID}\".");
                    return progID;
                }
                return FindApplicationProgIdFromVbeMenu(vbe);
            }
        }

        private static string GetHostReferenceName(VBProject vbProject)
        {
            // the 2nd reference of a VBA project is the host application's object library
            return vbProject.References.Item(2).Name;
        }

        /// <summary>
        /// Returns the ProgID from the first project whose host reference can be read, or null.
        /// </summary>
        public static string FindProgIdFromFirstReadableProject(IEnumerable<Func<string>> hostReferenceNameReaders)
        {
            foreach (var readHostReferenceName in hostReferenceNameReaders)
            {
                string hostReferenceName;
                try
                {
                    hostReferenceName = readHostReferenceName();
                }
                catch (Exception ex) when (ex is COMException || ex is NullReferenceException)
                {
                    Logger.Log(ex);
                    continue;
                }

                if (!string.IsNullOrEmpty(hostReferenceName))
                    return $"{hostReferenceName}.Application";
            }
            return null;
        }

        private static string FindApplicationProgIdFromVbeMenu(VBE vbe)
        {
            using (new BlockLogger())
            {
                try
                {
                    var cbarControl = vbe.CommandBars["File"].FindControl(Id: 752);
                    var cbarCaption = cbarControl.Caption;
                    var appName = cbarCaption.Substring(cbarCaption.LastIndexOf(" ")).Trim();
                    var progID = $"{appName}.Application";
                    Logger.Log($"Found ProgID in VBE menu: \"{progID}\".");
                    return progID;
                }
                catch (NullReferenceException ex)
                {
                    Logger.Log(ex);
                    return null;
                }
            }
        }

        private static Type GetAccessApplicationTypeForComObject(object accessComObject)
        {
            using (new BlockLogger())
            {
                return ComTools.GetTypeForComObject(accessComObject, AccessApplicationProgID);
            }
        }

        public static OfficeApplicationHelper GetOfficeApplicationHelper(VBE vbe, ref object hostApplication, bool releaseApplicationComObjectOnDispose = false)
        {
            using (new BlockLogger())
            {
                bool isAccessApplication;
                if (hostApplication is null)
                {
                    hostApplication = FindHostApplicationFromVBE(vbe, out isAccessApplication);
                }
                else
                {
                    isAccessApplication = GetAccessApplicationTypeForComObject(hostApplication) != null;
                }

                return hostApplication is null ? new VbeOnlyApplicatonHelper(vbe) : GetOfficeApplicationHelper(hostApplication, isAccessApplication, releaseApplicationComObjectOnDispose);
            }
        }

        private static OfficeApplicationHelper GetOfficeApplicationHelper(object hostApplication, bool isAccessApplication, bool releaseApplicationComObjectOnDispose)
        {
            using (new BlockLogger())
            {
                OfficeApplicationHelper applicationHelper;
                if (isAccessApplication)
                {
                    Logger.Log("Access application");
                    applicationHelper = new AccessApplicationHelper(hostApplication, releaseApplicationComObjectOnDispose);
                }
                else
                {
                    applicationHelper = new OfficeApplicationHelper(hostApplication);
                }
                return applicationHelper;
            }
        }

    }
}
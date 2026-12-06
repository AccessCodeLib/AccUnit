using AccessCodeLib.AccUnit.Interfaces;
using AccessCodeLib.AccUnit.Tools.VBA;
using AccessCodeLib.Common.Tools.Logging;
using AccessCodeLib.Common.VBIDETools;
using Microsoft.Vbe.Interop;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace AccessCodeLib.AccUnit
{
    public class TestRowGenerator
    {
        public string TestName { get; set; }
        public VBProject ActiveVBProject { get; set; }

        /*
        public void GetTestData(TestDataBuilder databuilder)
        {
            GetTestData(databuilder, null);
        }

        public void GetTestData(_TestDataBuilder databuilder, TestClassMemberInfo memberinfo)
        {
            var rows = GetTestRows(databuilder.MethodName);
            var testRowFilter = (memberinfo != null ? memberinfo.TestRowFilter : null);

            if (testRowFilter != null && testRowFilter.Count > 0)
            {
                foreach (var rowindex in testRowFilter)
                {
                    try
                    {
                        var row = rows[rowindex];
                        CallDataBuilderUse(databuilder, row);
                    }
                    catch (IndexOutOfRangeException ex) // row deleted in source code?
                    {
                        Logger.Log(string.Format("TestRowGenerator AddRow [rowindex {0}]: {1}", rowindex, ex.Message));
                    }
                }
            }
            else
            {
                foreach (var row in rows)
                {
                    CallDataBuilderUse(databuilder, row);
                }
            }

            if (memberinfo != null)
                memberinfo.TestRows.AddRange(rows);

        }

        private static void CallDataBuilderUse(_TestDataBuilder databuilder, ITestRow row)
        {
            var arg = row.Args[0];
            var arrayLength = row.Args.Count - 1;
            var args = new object[arrayLength];
            Array.Copy(row.Args.ToArray(), 1, args, 0, arrayLength);
            databuilder.Use(ref arg, args).TestName(GetTestFixtureRowName(row));
        }
        

        private static string GetTestFixtureRowName(ITestRow row)
        {
            //return row.Name != null ? string.Format("Row{0}{1} {2}", row.Index + 1, RowNameDelimiter, row.Name) : string.Format("Row{0}", row.Index + 1);
            return row.TestFixtureRowName;
        }

        */

        private Queue<ITestRow> _rowCollection = new Queue<ITestRow>();

        public ITestRow AddRow(params object[] args)
        {
            ITestRow row = new TestRow(args);
            _rowCollection.Enqueue(row);
            row.Index = _rowCollection.Count - 1;
            Logger.Log(string.Format("Row index: {0}", row.Index));
            return row;
        }

        private sealed class CompiledClassRowCode
        {
            public string SourceCode { get; set; }
            public TestRowGeneratorCode RowCode { get; set; }
        }

        // Compiling runs vbc.exe (~0.3 s), so the rows of a test class are compiled once and reused
        // as long as the source code of the class does not change.
        private static readonly Dictionary<string, CompiledClassRowCode> CompiledClassRowCodeCache =
            new Dictionary<string, CompiledClassRowCode>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Clear at the start of a test run: row values can contain constants of other modules.
        /// </summary>
        public static void ClearCompiledRowCode()
        {
            CompiledClassRowCodeCache.Clear();
        }

        public ITestRow[] GetTestRows(string methodName)
        {
            using (new BlockLogger())
            {
                using (var m = new CodeModuleContainer(ActiveVBProject))
                {
                    var codeModuleReader = m.GetCodeModulReader(TestName);
                    var classRowCode = GetCompiledClassRowCode(codeModuleReader);
                    if (classRowCode != null)
                    {
                        return CollectRows(classRowCode, methodName);
                    }

                    // The rows of the class could not be compiled together: compile only this procedure,
                    // so that a compile error refers to it and the other procedures still get their rows.
                    var procHeader = codeModuleReader.GetProcedureHeader(methodName);
                    return GetRowsFromProcHeader(procHeader, methodName);
                }
            }
        }

        internal ITestRow[] GetRowsFromProcHeader(string procheader, string procname)
        {
            using (new BlockLogger())
            {
                var testParams = GetRowTestParamStrings(procheader, procname);
                var rowCodeByProcedure = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                if (testParams.Length > 0)
                {
                    rowCodeByProcedure.Add(procname, GetTestRowLines(testParams));
                }
                return CollectRows(TestRowGeneratorCode.Compile(rowCodeByProcedure), procname);
            }
        }

        private TestRowGeneratorCode GetCompiledClassRowCode(CodeModuleReader codeModuleReader)
        {
            var sourceCode = codeModuleReader.SourceCode;
            if (!CompiledClassRowCodeCache.TryGetValue(TestName, out var compiled) || compiled.SourceCode != sourceCode)
            {
                compiled = new CompiledClassRowCode
                {
                    SourceCode = sourceCode,
                    RowCode = TryCompileClassRowCode(codeModuleReader)
                };
                CompiledClassRowCodeCache[TestName] = compiled;
            }
            return compiled.RowCode;
        }

        private TestRowGeneratorCode TryCompileClassRowCode(CodeModuleReader codeModuleReader)
        {
            using (new BlockLogger(TestName))
            {
                var rowCodeByProcedure = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var member in codeModuleReader.Members.FindAll(member => member.ProcKind == vbext_ProcKind.vbext_pk_Proc))
                {
                    var procHeader = codeModuleReader.GetProcedureHeader(member.Name, member.ProcKind);
                    var testParams = GetRowTestParamStrings(procHeader, member.Name);
                    if (testParams.Length > 0)
                    {
                        rowCodeByProcedure.Add(member.Name, GetTestRowLines(testParams));
                    }
                }

                try
                {
                    return TestRowGeneratorCode.Compile(rowCodeByProcedure);
                }
                catch (CouldNotCompileDynamicTestRowGeneratorException ex)
                {
                    Logger.Log(ex);
                    return null;
                }
            }
        }

        private ITestRow[] CollectRows(TestRowGeneratorCode rowCode, string procedureName)
        {
            _rowCollection = new Queue<ITestRow>();
            if (rowCode.ContainsProcedure(procedureName))
            {
                rowCode.InsertTestData(procedureName, this);
            }
            Logger.Log(string.Format("Rows erfasst: {0}", _rowCollection.Count));
            return _rowCollection.ToArray();
        }

        // ReSharper disable ReturnTypeCanBeEnumerable.Local
        internal string[] GetRowTestParamStrings(string procHeader, string procname)
        // ReSharper restore ReturnTypeCanBeEnumerable.Local
        {
            procHeader = procHeader.Replace("\r", "");
            const string commentExtenstion = @"(\s*|\s*\'.*)";

            var pattern = string.Format(@"^\s*\'\s*(AccUnit:Row|TestManager\.Row|{0})(\(.*\).*){1}$", procname, commentExtenstion);
            var convertProcHeaderLineRegex = new Regex(pattern,
                                                       RegexOptions.CultureInvariant | RegexOptions.Multiline | RegexOptions.IgnoreCase);
            var testparams = new List<string>();
            foreach (var paramString in from Match m in convertProcHeaderLineRegex.Matches(procHeader)
                                        let parameterList = GetCheckedParameterList(m.Groups[2].Value)
                                        let optionalComment = m.Groups[3].Value
                                        select ConvertVbaParamStringToVB(parameterList) + optionalComment)
            {
                testparams.Add(paramString);
                Logger.Log(paramString);
            }
            return testparams.ToArray();
        }

        private static readonly Regex ParamStringNameProcedureRegex = new Regex(@"\.Name\(", RegexOptions.CultureInvariant | RegexOptions.Compiled | RegexOptions.Multiline | RegexOptions.IgnoreCase);
        private static readonly Regex ParamStringNamePropertyRegex = new Regex(@"(.*)Name\s*=\s*(.*)", RegexOptions.CultureInvariant | RegexOptions.Compiled | RegexOptions.Multiline | RegexOptions.IgnoreCase);
        private static string GetCheckedParameterList(string paramstring)
        {
            paramstring = ParamStringNameProcedureRegex.Replace(paramstring, ".SetName("); //issue 81

            var match = ParamStringNamePropertyRegex.Match(paramstring);
            if (match.Success)
            {
                var nameString = match.Groups[2].Value;
                if (nameString.IndexOf("\"", StringComparison.Ordinal) != 0)
                    nameString = "\"" + nameString.TrimEnd();

                if (nameString.LastIndexOf("\"", StringComparison.Ordinal) == 0)
                {
                    var commentStartIndex = nameString.LastIndexOf("'", StringComparison.Ordinal);

                    if (commentStartIndex > 0)
                    {
                        nameString = nameString.Substring(0, commentStartIndex - 1) + "\" " + nameString.Substring(commentStartIndex);
                    }
                    else
                        nameString += "\"";
                }

                paramstring = match.Groups[1] + "Name=" + nameString;
            }
            return paramstring;
        }

        private static readonly Regex ParamStringDbNullRegex = new Regex(@"([\(\,]?)\s*(Null)\s*([\)\,])", RegexOptions.CultureInvariant | RegexOptions.Compiled | RegexOptions.Multiline | RegexOptions.IgnoreCase);
        private string ConvertVbaParamStringToVB(string paramstring)
        {
            var tempString = ParamStringDbNullRegex.Replace(paramstring,
                                                               m =>
                                                               string.Format("{0}{1}{2}", m.Groups[1].Value,
                                                                             "DBNull.Value", m.Groups[3].Value));
            tempString = ConvertVbArrayStringsToVB(tempString);
            tempString = ConvertConstantStringsToVB(tempString);
            tempString = tempString.Replace(".Tags(", ".AddTags(");
            return "TestManager.AddRow" + tempString;
        }

        private static readonly Regex VbArrayStringRegex = new Regex(@"([\(\,]?)\s*(Array\((.*)\))\s*([\)\,])", RegexOptions.CultureInvariant | RegexOptions.Compiled | RegexOptions.Multiline | RegexOptions.IgnoreCase);
        private string ConvertVbArrayStringsToVB(string paramstring)
        {
            Logger.Log(string.Format("Fill params, replace constants"));

            var test = VbArrayStringRegex.Match(paramstring);

            var tempString = VbArrayStringRegex.Replace(paramstring,
                                                            m =>
                                                            string.Format("{0}{1}{2}", m.Groups[1].Value,
                                                                          "New Object() {New Object() {" + m.Groups[3].Value + "}}", m.Groups[4].Value));
                                // Note: workaround: New Object() {1, 2, 3} creates 3 params and not an array
            Logger.Log("completed");
            return tempString;
        }

        private static readonly Regex ConstantStringRegex = new Regex(@"([\(\,]?)\s*([A-z\.]+)\s*([\)\,])", RegexOptions.CultureInvariant | RegexOptions.Compiled | RegexOptions.Multiline | RegexOptions.IgnoreCase);
        private string ConvertConstantStringsToVB(string paramstring)
        {
            Logger.Log(string.Format("Fill params, replace constants"));

            var tempString = ConstantStringRegex.Replace(paramstring,
                                                            m =>
                                                            string.Format("{0}{1}{2}", m.Groups[1].Value,
                                                                             ReplaceParamConstantStringWithValue(m.Groups[2].Value), m.Groups[3].Value));
            Logger.Log("completed");
            return tempString;
        }

        private static string ReplaceParamConstantStringWithValue(string paramstring)
        {
            Logger.Log(string.Format("input: >{0}.<", paramstring));

            var parts = paramstring.Split('.');
            object value = null;

            switch (parts.Length)
            {
                case 1:
                    var enumValue = VbaTools.ConstantsDictionary.GetEnumValue(parts[0]);
                    if (enumValue != null)
                    {
                        value = (int)enumValue;
                        break;
                    }
                    value = VbaTools.ConstantsDictionary.GetConstantValue(parts[0]);
                    break;
                case 2:
                    value = VbaTools.ConstantsDictionary.GetEnumValue(parts[0], parts[1]) ?? VbaTools.ConstantsDictionary.GetConstantValue(parts[0], parts[1]);
                    break;
                case 3:
                    if (parts[0].Equals("VBA", StringComparison.InvariantCultureIgnoreCase))
                    {
                        value = VbaTools.ConstantsDictionary.GetEnumValue(parts[1], parts[2]) ?? VbaTools.ConstantsDictionary.GetConstantValue(parts[1], parts[2]);
                    }
                    break;
            }

            return value != null ? value.ToString() : paramstring;

        }

        private static string GetTestRowLines(IEnumerable<string> testparams)
        {
            return testparams.Aggregate<string, string>(null, (current, paramString) => current + string.Format("{0}\r\n", paramString));
        }

    }
}

using AccessCodeLib.Common.Tools.Logging;
using System;
using System.CodeDom.Compiler;
using System.Collections.Generic;
using System.Reflection;
using System.Text;

namespace AccessCodeLib.AccUnit
{
    /// <summary>
    /// Compiled VB.NET code that inserts the test rows of one or more procedures.
    /// Compiling runs vbc.exe, so the rows of all procedures of a test class are compiled together.
    /// </summary>
    public class TestRowGeneratorCode
    {
        private const string GeneratorClassName = "DynamicTestRowGenerator";
        private const string InsertTestDataMethodPrefix = "InsertTestData";

        private readonly object _generator;
        private readonly Dictionary<string, string> _methodNamesByProcedure;

        private TestRowGeneratorCode(object generator, Dictionary<string, string> methodNamesByProcedure)
        {
            _generator = generator;
            _methodNamesByProcedure = methodNamesByProcedure;
        }

        /// <param name="rowCodeByProcedure">procedure name => VB.NET code lines calling TestManager.AddRow</param>
        public static TestRowGeneratorCode Compile(IDictionary<string, string> rowCodeByProcedure)
        {
            if (rowCodeByProcedure is null)
                throw new ArgumentNullException(nameof(rowCodeByProcedure));

            using (new BlockLogger($"{rowCodeByProcedure.Count} procedure(s)"))
            {
                var methodNamesByProcedure = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                if (rowCodeByProcedure.Count == 0)
                {
                    // nothing to compile: no procedure has test rows
                    return new TestRowGeneratorCode(null, methodNamesByProcedure);
                }

                var methods = new StringBuilder();
                foreach (var procedureRowCode in rowCodeByProcedure)
                {
                    var methodName = InsertTestDataMethodPrefix + methodNamesByProcedure.Count;
                    methodNamesByProcedure.Add(procedureRowCode.Key, methodName);
                    methods.Append(GetMethodSource(methodName, procedureRowCode.Value));
                }

                var generator = CreateGenerator(GetClassSource(methods.ToString()));
                return new TestRowGeneratorCode(generator, methodNamesByProcedure);
            }
        }

        public bool ContainsProcedure(string procedureName)
        {
            return _methodNamesByProcedure.ContainsKey(procedureName);
        }

        public void InsertTestData(string procedureName, object testManager)
        {
            var methodName = _methodNamesByProcedure[procedureName];
            try
            {
                _generator.GetType().GetMethod(methodName).Invoke(_generator, new[] { testManager });
            }
            catch (TargetInvocationException xcp)
            {
                throw xcp.InnerException;
            }
        }

        private static string GetMethodSource(string methodName, string rowCode)
        {
            return @"
  Public Sub " + methodName + @"(TestManager As Object)
      " + rowCode + @"
  End Sub
";
        }

        private static string GetClassSource(string methods)
        {
            return @"
Imports System
Imports System.Reflection
Public class " + GeneratorClassName + @"
" + methods + @"
End Class";
        }

        private static object CreateGenerator(string sourceCode)
        {
            using (var codeProvider = new Microsoft.VisualBasic.VBCodeProvider())
            {
                var results = codeProvider.CompileAssemblyFromSource(new CompilerParameters(), sourceCode);
                if (results.Errors.HasErrors)
                {
                    throw new CouldNotCompileDynamicTestRowGeneratorException(results);
                }
                return results.CompiledAssembly.CreateInstance(GeneratorClassName);
            }
        }
    }
}

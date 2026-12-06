using AccessCodeLib.AccUnit.Configuration;
using AccessCodeLib.AccUnit.Interfaces;
using AccessCodeLib.AccUnit.Interop;
using AccessCodeLib.Common.Tools.Logging;
using AccessCodeLib.Common.VBIDETools;
using Microsoft.Vbe.Interop;
using System;
using System.Collections.Generic;

namespace AccessCodeLib.AccUnit.VbeAddIn
{
    class TestSuiteManager : IDisposable
    {
        public delegate void TestSuiteInitializedEventHandler(ITestSuite suite);
        public event TestSuiteInitializedEventHandler TestSuiteInitialized;

        public delegate void TestResultReporterRequestEventHandler(ref IList<ITestResultReporter> reporters);
        public event TestResultReporterRequestEventHandler TestResultReporterRequest;

        /*
        public delegate void TestCountChangedEventHandler(int number);
        public event TestCountChangedEventHandler TestCountChanged;
        */

        private Interfaces.IVBATestSuite _vbaTestSuite;

        private OfficeApplicationHelper _officeApplicationHelper;
        public OfficeApplicationHelper OfficeApplicationHelper
        {
            get { return _officeApplicationHelper; }
            set
            {
                _officeApplicationHelper = value;
            }
        }

        public Interfaces.IVBATestSuite TestSuite
        {
            get
            {
                if (_vbaTestSuite == null)
                {
                    InitTestSuite();
                }
                return _vbaTestSuite;
            }
        }

        public VBProject ActiveVBProject
        {
            get
            {
                return ((VBATestSuite)TestSuite).ActiveVBProject;
            }
        }

        private void InitTestSuite()
        {
            using (new BlockLogger())
            {
                try
                {
                    _vbaTestSuite = CreateVbaTestSuite(OfficeApplicationHelper);
                    TestSuiteInitialized?.Invoke(_vbaTestSuite);
                }
                catch (Exception ex)
                {
                    // Do not hand out a silent null: VBA would fail later with a meaningless message.
                    // The exception reaches VBA as COM error (Err.Description contains the message);
                    // UI callers show it themselves.
                    Logger.Log(ex);
                    throw new InvalidOperationException("AccUnit test suite could not be initialized: " + ex.Message, ex);
                }
            }
        }

        private Interfaces.IVBATestSuite CreateVbaTestSuite(OfficeApplicationHelper applicationHelper)
        {
            using (new BlockLogger())
            {
                Interfaces.IVBATestSuite vbaTestSuite;
                var accUnitFactory = new Interop.AccUnitFactory();
                if (applicationHelper is AccessApplicationHelper accessApplicationHelper)
                {
                    Logger.Log("Access application");
                    // typed as IAccessApplicationHelper, otherwise the overload with object hostApplication
                    // is chosen, which wraps the helper itself as if it were the Access application
                    vbaTestSuite = accUnitFactory.AccessTestSuite(accessApplicationHelper);
                }
                else
                {
                    vbaTestSuite = accUnitFactory.VBATestSuite(applicationHelper);
                }

                IList<ITestResultReporter> reporters = new List<ITestResultReporter>();
                TestResultReporterRequest?.Invoke(ref reporters);
                foreach (ITestResultReporter reporter in reporters)
                {
                    vbaTestSuite.AppendTestResultReporter(reporter);
                }

                return vbaTestSuite;
            }
        }

        public IAssert Assert
        {
            get
            {
                var accUnitFactory = new Interop.AccUnitFactory();
                return accUnitFactory.Assert;
            }
        }

        public IConstraintBuilder ConstraintBuilder
        {
            get
            {
                var accUnitFactory = new Interop.AccUnitFactory();
                return accUnitFactory.ConstraintBuilder;
            }
        }

        public IAccUnitFactory AccUnitFactory
        {
            get
            {
                return new Interop.AccUnitFactory();
            }
        }

        public Interop.ICodeCoverageTracker CodeCoverageTracker
        {
            get
            {
                return new Interop.CodeCoverageTracker(OfficeApplicationHelper.CurrentVBProject);
            }
        }

        public IErrorTrappingObserver ErrorTrappingObserver
        {
            get
            {
                if (!(OfficeApplicationHelper is AccessApplicationHelper))
                {
                    throw new NotSupportedException("ErrorTrappingObserver is only supported in Microsoft Access.");
                }

                return new AccessErrorTrappingObserver(OfficeApplicationHelper.Application);
            }
        }

        #region IDisposable Support

        bool _disposed;

        protected virtual void Dispose(bool disposing)
        {
            if (_disposed) return;

            if (disposing)
            {
                DisposeManagedResources();
            }

            DisposeUnmanagedResources();
            _disposed = true;
        }

        private void DisposeUnmanagedResources()
        {
            OfficeApplicationHelper = null;
        }

        private void DisposeManagedResources()
        {
            DisposeVbaTestSuite();
        }

        private void DisposeVbaTestSuite()
        {
            if (_vbaTestSuite == null)
                return;

            using (new BlockLogger())
            {
                try
                {
                    _vbaTestSuite.Dispose();
                    Logger.Log("_vbaTestSuite disposed");
                }
                catch (Exception exception)
                {
                    Logger.Log(exception);
                }
                finally
                {
                    _vbaTestSuite = null;
                }
            }
        }

        public void Dispose()
        {
            using (new BlockLogger())
            {
                Dispose(true);
                GC.SuppressFinalize(this);
            }
        }

        ~TestSuiteManager()
        {
            Dispose(false);
        }
        #endregion

    }
}

// This file is Part of CalDavSynchronizer (http://outlookcaldavsynchronizer.sourceforge.net/)
// Copyright (c) 2015 Gerhard Zehetbauer
// Copyright (c) 2015 Alexander Nimmervoll
// 
// This program is free software: you can redistribute it and/or modify
// it under the terms of the GNU Affero General Public License as
// published by the Free Software Foundation, either version 3 of the
// License, or (at your option) any later version.
// 
// This program is distributed in the hope that it will be useful,
// but WITHOUT ANY WARRANTY; without even the implied warranty of
// MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
// GNU Affero General Public License for more details.
// 
// You should have received a copy of the GNU Affero General Public License
// along with this program.  If not, see <http://www.gnu.org/licenses/>.

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using CalDavSynchronizer.ChangeWatching;
using CalDavSynchronizer.Contracts;
using CalDavSynchronizer.Implementation;
using CalDavSynchronizer.Reports;
using CalDavSynchronizer.Scheduling;
using CalDavSynchronizer.Synchronization;
using GenSync;
using GenSync.EntityRepositories;
using GenSync.Logging;
using GenSync.Synchronization;
using log4net;
using log4net.Core;
using NUnit.Framework;
using Moq;

namespace CalDavSynchronizer.UnitTest.Scheduling
{
    [TestFixture]
    public class SynchronizationProfileRunnerFixture
    {
        private const int MaxSucessiveWarnings = 2;

        private Mock<ISynchronizerFactory> _synchronizerFactory;
        private ILog _originalLogger;
        private SynchronizationProfileRunner _synchronizationProfileRunner;
        private TestSynchronizationReportSink _synchronizationReportSink;
        private StubDateTimeProvider _dateTimeProvider;
        private List<string> _loggedInfoMessages = new List<string>();

        [SetUp]
        public void SetUp()
        {
            _loggedInfoMessages.Clear();
            _synchronizerFactory = new Mock<ISynchronizerFactory>();
            _dateTimeProvider = new StubDateTimeProvider();
            _synchronizationReportSink = new TestSynchronizationReportSink();
            _synchronizationProfileRunner = new SynchronizationProfileRunner(
                _synchronizerFactory.Object,
                _synchronizationReportSink,
                Mock.Of<IFolderChangeWatcherFactory>(),
                delegate { },
                Mock.Of<ISynchronizationRunLogger>(),
                _dateTimeProvider,
                new Guid());

            var logger = new Mock<ILog>();
            logger.Setup(l => l.Info(It.IsAny<object>()))
                .Callback<object>(message => _loggedInfoMessages.Add((string)message));
            logger.SetupGet(l => l.Logger).Returns(Mock.Of<ILogger>());
            _originalLogger = (ILog)typeof(SynchronizationProfileRunner).GetField("s_logger",
                System.Reflection.BindingFlags.Static | System.Reflection.BindingFlags.NonPublic).GetValue(null);
            SetSynchronizationProfileRunnerLogger(logger.Object);
        }

        [TearDown]
        public void TearDown()
        {
            if (_originalLogger != null)
                SetSynchronizationProfileRunnerLogger(_originalLogger);
        }

        async Task SetupSynchronizerFactory(IOutlookSynchronizer synchronizer)
        {
            var options = new Options {SynchronizationIntervalInMinutes = 1, Name = "TestProfile"};
            var generalOptions = new GeneralOptions {MaxSucessiveWarnings = MaxSucessiveWarnings};
            _synchronizerFactory.Setup(f => f.CreateSynchronizer(options, generalOptions)).Returns(Task.FromResult(synchronizer));
            await _synchronizationProfileRunner.UpdateOptions(options, generalOptions);
        }

        [Test]
        public async Task RunNoThrowAndRescheduleIfNotRunning()
        {
            var synchronizer = new StubSynchronizer();
            await SetupSynchronizerFactory(synchronizer);
            var synchronizationTask1 = _synchronizationProfileRunner.RunAndRescheduleNoThrow(true);
            var synchronizationTask2 = _synchronizationProfileRunner.RunAndRescheduleNoThrow(true);
            var synchronizationTask3 = _synchronizationProfileRunner.RunAndRescheduleNoThrow(true);
            var synchronizationTask4 = _synchronizationProfileRunner.RunAndRescheduleNoThrow(true);

            Assert.That(synchronizationTask1.IsCompleted, Is.False);
            Assert.That(synchronizationTask2.IsCompleted, Is.True);
            Assert.That(synchronizationTask3.IsCompleted, Is.True);
            Assert.That(synchronizationTask4.IsCompleted, Is.True);

            synchronizer.FinishSynchronizationEvent.Set();

            await synchronizationTask1;

            Assert.That(synchronizer.RunCount, Is.EqualTo(2));
        }

        [Test]
        public async Task RunAndRescheduleNoThrow_SynchronizerThrowsOverloadException_ReportsErrorWhenTriggeredManually()
        {
            var synchronizerBehavior = new SynchronizerMockBehavior();
            await SetupWithMock(synchronizerBehavior);

            synchronizerBehavior.ThrowOverloadException = true;
            await Synchronize(false);
            await Synchronize(true);
            CollectionAssert.AreEqual(
                new[]
                {
                    new {HasWarnings = true, HasErrors = false},
                    new {HasWarnings = false, HasErrors = true}
                },
                _synchronizationReportSink.Reports.Select(r => new {r.HasWarnings, r.HasErrors}));


            _synchronizationReportSink.Reports.Clear();
            await Synchronize(false);
            await Synchronize(true);
            await Synchronize(false);
            await Synchronize(false);
            await Synchronize(false);
            await Synchronize(true);
            await Synchronize(false);
            CollectionAssert.AreEqual(
                new[]
                {
                    new {HasWarnings = true, HasErrors = false},
                    new {HasWarnings = false, HasErrors = true},
                    new {HasWarnings = true, HasErrors = false},
                    new {HasWarnings = true, HasErrors = false},
                    new {HasWarnings = false, HasErrors = true},
                    new {HasWarnings = false, HasErrors = true},
                    new {HasWarnings = true, HasErrors = false},
                },
                _synchronizationReportSink.Reports.Select(r => new {r.HasWarnings, r.HasErrors}));
        }

        [Test]
        public async Task RunAndRescheduleNoThrow_SynchronizerThrowsOverloadException_ReportsErrorAfterThresholdIsExceeded()
        {
            var synchronizerBehavior = new SynchronizerMockBehavior();
            await SetupWithMock(synchronizerBehavior);

            synchronizerBehavior.ThrowOverloadException = true;
            await Synchronize(false);
            await Synchronize(false);
            CollectionAssert.AreEqual(
                new[]
                {
                    new {HasWarnings = true, HasErrors = false},
                    new {HasWarnings = true, HasErrors = false}
                },
                _synchronizationReportSink.Reports.Select(r => new {r.HasWarnings, r.HasErrors}));


            _synchronizationReportSink.Reports.Clear();
            synchronizerBehavior.ThrowOverloadException = false;
            await Synchronize(false);
            await Synchronize(false);
            await Synchronize(false);
            await Synchronize(false);
            CollectionAssert.AreEqual(
                new[]
                {
                    new {HasWarnings = false, HasErrors = false},
                    new {HasWarnings = false, HasErrors = false},
                    new {HasWarnings = false, HasErrors = false},
                    new {HasWarnings = false, HasErrors = false}
                },
                _synchronizationReportSink.Reports.Select(r => new {r.HasWarnings, r.HasErrors}));


            _synchronizationReportSink.Reports.Clear();
            synchronizerBehavior.ThrowOverloadException = true;
            await Synchronize(false);
            await Synchronize(false);
            await Synchronize(false);
            CollectionAssert.AreEqual(
                new[]
                {
                    new {HasWarnings = true, HasErrors = false},
                    new {HasWarnings = true, HasErrors = false},
                    new {HasWarnings = false, HasErrors = true}
                },
                _synchronizationReportSink.Reports.Select(r => new {r.HasWarnings, r.HasErrors}));


            _synchronizationReportSink.Reports.Clear();
            await Synchronize(false);
            await Synchronize(false);
            await Synchronize(false);
            await Synchronize(false);
            CollectionAssert.AreEqual(
                new[]
                {
                    new {HasWarnings = true, HasErrors = false},
                    new {HasWarnings = true, HasErrors = false},
                    new {HasWarnings = false, HasErrors = true},
                    new {HasWarnings = true, HasErrors = false},
                },
                _synchronizationReportSink.Reports.Select(r => new {r.HasWarnings, r.HasErrors}));


            _synchronizationReportSink.Reports.Clear();
            await Synchronize(false);
            await Synchronize(false);
            await Synchronize(false);
            await Synchronize(false);
            await Synchronize(false);
            await Synchronize(false);
            synchronizerBehavior.ThrowOverloadException = false;
            await Synchronize(false);
            await Synchronize(false);
            await Synchronize(false);
            CollectionAssert.AreEqual(
                new[]
                {
                    new {HasWarnings = true, HasErrors = false},
                    new {HasWarnings = false, HasErrors = true},
                    new {HasWarnings = true, HasErrors = false},
                    new {HasWarnings = true, HasErrors = false},
                    new {HasWarnings = false, HasErrors = true},
                    new {HasWarnings = true, HasErrors = false},
                    new {HasWarnings = false, HasErrors = false},
                    new {HasWarnings = false, HasErrors = false},
                    new {HasWarnings = false, HasErrors = false},
                },
                _synchronizationReportSink.Reports.Select(r => new {r.HasWarnings, r.HasErrors}));
        }

        private async Task SetupWithMock(SynchronizerMockBehavior mockBehavior)
        {
            var synchronizer = new Mock<IOutlookSynchronizer>(MockBehavior.Strict);
            await SetupSynchronizerFactory(synchronizer.Object);

            _dateTimeProvider.Now = new DateTime(2000, 1, 1);

            synchronizer.Setup(x => x.Synchronize(It.Is<ISynchronizationLogger>(l => l != null)))
                .Returns(() =>
                {
                    if (mockBehavior.ThrowOverloadException)
                        throw new WebRepositoryOverloadException(null, new Exception());
                    return Task.CompletedTask;
                });
        }

        private async Task Synchronize(bool wasManuallyTriggered)
        {
            _dateTimeProvider.Now += TimeSpan.FromMinutes(5);
            await _synchronizationProfileRunner.RunAndRescheduleNoThrow(wasManuallyTriggered);
        }


        [Test]
        public async Task RunAndRescheduleNoThrow_SynchronizerThrowsOverloadExceptionWithPostponeDate_DoesntReportAnErrorAndWaitsTilDatePassed()
        {
            var synchronizer = new Mock<IOutlookSynchronizer>(MockBehavior.Strict);
            await SetupSynchronizerFactory(synchronizer.Object);

            _dateTimeProvider.Now = new DateTime(2000, 1, 1);

            synchronizer.Setup(x => x.Synchronize(It.Is<ISynchronizationLogger>(l => l != null)))
                .Throws(new WebRepositoryOverloadException(new DateTime(2000, 1, 5), new Exception()));

            await _synchronizationProfileRunner.RunAndRescheduleNoThrow(false);
            _dateTimeProvider.Now += TimeSpan.FromMinutes(5);
            await _synchronizationProfileRunner.RunAndRescheduleNoThrow(false);
            _dateTimeProvider.Now += TimeSpan.FromMinutes(5);
            await _synchronizationProfileRunner.RunAndRescheduleNoThrow(false);
            _dateTimeProvider.Now += TimeSpan.FromMinutes(5);
            await _synchronizationProfileRunner.RunAndRescheduleNoThrow(false);

            synchronizer.Verify(x => x.Synchronize(It.Is<ISynchronizationLogger>(l => l != null)), Times.Once);

            Assert.That(
                _loggedInfoMessages.Count,
                Is.EqualTo(3));

            Assert.That(
                _loggedInfoMessages.All(m => m == $"Profile 'TestProfile' will not run, since it is postponed until '{new DateTime(2000, 1, 5)}'"),
                Is.True);

            Assert.That(
                _synchronizationReportSink.Reports.Count,
                Is.EqualTo(1));

            Assert.That(
                _synchronizationReportSink.Reports.Any(r => r.HasErrors),
                Is.False);

            _synchronizationReportSink.Reports.Clear();

            _dateTimeProvider.Now += TimeSpan.FromDays(5);

            synchronizer.Invocations.Clear();
            synchronizer.Setup(x => x.Synchronize(It.Is<ISynchronizationLogger>(l => l != null)))
                .Returns(Task.CompletedTask);

            await _synchronizationProfileRunner.RunAndRescheduleNoThrow(false);
            _dateTimeProvider.Now += TimeSpan.FromMinutes(5);
            await _synchronizationProfileRunner.RunAndRescheduleNoThrow(false);
            _dateTimeProvider.Now += TimeSpan.FromMinutes(5);
            await _synchronizationProfileRunner.RunAndRescheduleNoThrow(false);
            _dateTimeProvider.Now += TimeSpan.FromMinutes(5);
            await _synchronizationProfileRunner.RunAndRescheduleNoThrow(false);

            synchronizer.Verify(x => x.Synchronize(It.Is<ISynchronizationLogger>(l => l != null)), Times.Exactly(4));

            Assert.That(
                _synchronizationReportSink.Reports.Count,
                Is.EqualTo(4));

            Assert.That(
                _synchronizationReportSink.Reports.Any(r => r.HasErrors),
                Is.False);
        }


        void SetSynchronizationProfileRunnerLogger(ILog logger)
        {
            var field = typeof(SynchronizationProfileRunner).GetField("s_logger", System.Reflection.BindingFlags.GetField | System.Reflection.BindingFlags.Static | System.Reflection.BindingFlags.NonPublic);
            field.SetValue(null, logger);
        }

        private class StubSynchronizer : IOutlookSynchronizer
        {
            private int _runCount;
            private ManualResetEventSlim _finishSynchronizationEvent = new ManualResetEventSlim();

            public ManualResetEventSlim FinishSynchronizationEvent
            {
                get { return _finishSynchronizationEvent; }
            }

            public int RunCount
            {
                get { return _runCount; }
            }

            public Task Synchronize(ISynchronizationLogger logger)
            {
                _runCount++;
                return Task.Run(() => FinishSynchronizationEvent.Wait());
            }

            public Task SynchronizePartial(IEnumerable<IOutlookId> outlookIds, ISynchronizationLogger logger)
            {
                throw new NotImplementedException();
            }
        }


        class TestSynchronizationReportSink : ISynchronizationReportSink
        {
            public void PostReport(SynchronizationReport report)
            {
                Reports.Add(report);
            }

            public List<SynchronizationReport> Reports { get; } = new List<SynchronizationReport>();
        }

        class StubDateTimeProvider : IDateTimeProvider
        {
            public DateTime Now { get; set; }
        }


        class SynchronizerMockBehavior
        {
            public bool ThrowOverloadException { get; set; }
        }
    }
}
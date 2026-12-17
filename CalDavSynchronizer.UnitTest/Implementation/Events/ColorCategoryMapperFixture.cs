using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using CalDavSynchronizer.Contracts;
using CalDavSynchronizer.DataAccess;
using CalDavSynchronizer.Implementation.Common;
using CalDavSynchronizer.Implementation.Events;
using CalDavSynchronizer.Ui;
using GenSync.Logging;
using Microsoft.Office.Interop.Outlook;
using NUnit.Framework;
using Rhino.Mocks;

namespace CalDavSynchronizer.UnitTest.Implementation.Events
{
    [TestFixture]
    public class OutboundEventPolicyFixture
    {
        [TestCase(100, 0, false)]
        [TestCase(99, 100, false)]
        [TestCase(100, 100, true)]
        [TestCase(101, 100, true)]
        public void RecipientLimit(int count, int limit, bool expected)
        {
            Assert.That(EventEntityMapper.ReachesRecipientLimit(count, limit), Is.EqualTo(expected));
        }

        [TestCase("Normal, 大培训", "大培训", true)]
        [TestCase("Normal; Training", "training", true)]
        [TestCase("Training extra", "Training", false)]
        [TestCase(null, "Training", false)]
        [TestCase("Training", "", false)]
        public void CategoryLimit(string categories, string configured, bool expected)
        {
            Assert.That(EventEntityMapper.MatchesSkipCategory(categories, configured), Is.EqualTo(expected));
        }

        [TestCase(true, "small", "", 0, true)]
        [TestCase(false, "small", "", 1, false)]
        [TestCase(false, "", "small", 1, false)]
        public void BodyProtectionHonorsOmissionMarker(bool omitted, string local, string remote, int limit, bool expected)
        {
            Assert.That(EventEntityMapper.ProtectBodyByCondition(omitted, local, remote, limit), Is.EqualTo(expected));
        }

        [Test]
        public void BodyProtectionChecksBothSides()
        {
            var oversized = new string('x', 1025);
            Assert.That(EventEntityMapper.ProtectBodyByCondition(false, oversized, "", 1), Is.True);
            Assert.That(EventEntityMapper.ProtectBodyByCondition(false, "", oversized, 1), Is.True);
            Assert.That(EventEntityMapper.ProtectBodyByCondition(false, oversized, "", 0), Is.False);
        }

        [TestCase("abc", 2, "ab")]
        [TestCase("中文", 4, "中")]
        [TestCase("a😀b", 4, "a")]
        [TestCase("a😀b", 5, "a😀")]
        [TestCase("abc", 10, "abc")]
        public void TruncatesUtf8WithoutSplittingCharacters(string input, int maxBytes, string expected)
        {
            Assert.That(EventEntityMapper.TruncateUtf8(input, maxBytes), Is.EqualTo(expected));
        }

        [Test]
        public void Utf8SizeLimitUsesBytes()
        {
            Assert.That(EventEntityMapper.ExceedsKiB(new string('a', 1024), 1), Is.False);
            Assert.That(EventEntityMapper.ExceedsKiB(new string('a', 1025), 1), Is.True);
            Assert.That(EventEntityMapper.ExceedsKiB(new string('中', 342), 1), Is.True);
            Assert.That(EventEntityMapper.ExceedsKiB(new string('中', 342), 0), Is.False);
            Assert.That(EventEntityMapper.ExceedsKiB(null, 1), Is.False);
        }

        [Test]
        public void ConflictingProfilesAreRejectedOnlyForPotentiallyDestructiveWriters()
        {
            var a = new Options { CalenderUrl = "https://calendar.example.com/work/", SynchronizationMode = CalDavSynchronizer.Implementation.SynchronizationMode.ReplicateOutlookIntoServer };
            var b = new Options { CalenderUrl = "https://calendar.example.com/work", SynchronizationMode = CalDavSynchronizer.Implementation.SynchronizationMode.MergeInBothDirections };
            Assert.That(CalDavSynchronizer.Ui.Options.ViewModels.OptionsCollectionViewModel.HasConflictingServerWriters(a, b), Is.True);
            b.Inactive = true;
            Assert.That(CalDavSynchronizer.Ui.Options.ViewModels.OptionsCollectionViewModel.HasConflictingServerWriters(a, b), Is.False);
            b.Inactive = false;
            b.CalenderUrl = "https://calendar.example.com/training/";
            Assert.That(CalDavSynchronizer.Ui.Options.ViewModels.OptionsCollectionViewModel.HasConflictingServerWriters(a, b), Is.False);
        }

        [Test]
        public void FieldProtectionCanRecoverOnlyFromOriginalSide()
        {
            int state = FieldMappingProtection.Transition(0, FieldMappingProtection.OutlookBody, FieldMappingProtection.ServerBody, true, true);
            Assert.That(state, Is.EqualTo(FieldMappingProtection.OutlookBody));
            state = FieldMappingProtection.Transition(state, FieldMappingProtection.OutlookBody, FieldMappingProtection.ServerBody, false, false);
            Assert.That(state, Is.EqualTo(FieldMappingProtection.OutlookBody));
            state = FieldMappingProtection.Transition(state, FieldMappingProtection.OutlookBody, FieldMappingProtection.ServerBody, true, false);
            Assert.That(state, Is.Zero);
            state = FieldMappingProtection.Transition(state, FieldMappingProtection.OutlookBody, FieldMappingProtection.ServerBody, false, true);
            Assert.That(state, Is.EqualTo(FieldMappingProtection.ServerBody));
            state = FieldMappingProtection.Transition(state, FieldMappingProtection.OutlookBody, FieldMappingProtection.ServerBody, true, false);
            Assert.That(state, Is.EqualTo(FieldMappingProtection.ServerBody));
            Assert.That(FieldMappingProtection.Transition(state, FieldMappingProtection.OutlookBody, FieldMappingProtection.ServerBody, false, false), Is.Zero);
        }

        [TestCase("old", "old", true, true)]
        [TestCase("old", "changed", true, false)]
        [TestCase("old", "old", false, false)]
        [TestCase(null, null, true, false)]
        public void AttachmentMutationRequiresVerifiedUnchangedTarget(string baseline, string target, bool complete, bool expected)
        {
            Assert.That(ManagedEventAttachments.CanChangeLinkedAttachment(baseline, target, complete), Is.EqualTo(expected));
        }

        [Test]
        public void ManagedIdIsEscapedInAttachmentAction()
        {
            var uri = CalDavDataAccess.BuildManagedAttachmentActionUri(new Uri("https://cal.example.com/event.ics"), "attachment-update", "a&b=中");
            Assert.That(uri.Query, Is.EqualTo("?action=attachment-update&managed-id=a%26b%3D%E4%B8%AD"));
            Assert.Throws<ArgumentException>(() => CalDavDataAccess.BuildManagedAttachmentActionUri(uri, "attachment-remove", null));
        }

        [TestCase("https://p222-caldav.icloud.com.cn/calendar/", "https://gateway.icloud.com.cn/caldav/a/attach/b", true)]
        [TestCase("https://p222-caldav.icloud.com.cn/calendar/", "https://gateway.icloud.com/caldav/a/attach/b", false)]
        [TestCase("https://p222-caldav.icloud.com.cn.evil.example/calendar/", "https://gateway.icloud.com.cn/caldav/a/attach/b", false)]
        [TestCase("https://p222-caldav.icloud.com.cn/calendar/", "https://gateway.icloud.com.cn/other", false)]
        public void ICloudAttachmentGatewayRestrictedToSameRealm(string calendar, string attachment, bool expected)
        {
            Assert.That(CalDavDataAccess.IsAllowedManagedAttachmentUri(new Uri(calendar), new Uri(attachment)), Is.EqualTo(expected));
        }

        [Test]
        public void AttachmentLinkStorePersistsAndRemovesLinks()
        {
            var directory = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid().ToString("N"));
            var path = System.IO.Path.Combine(directory, "attachments.state");
            try
            {
                var store = new ManagedEventAttachments.AttachmentLinkStore(path);
                store.Save("event", new List<ManagedEventAttachments.AttachmentLink> { new ManagedEventAttachments.AttachmentLink { Id = "id", Hash = "hash", Name = "图片.jpg" } });
                var reopened = new ManagedEventAttachments.AttachmentLinkStore(path);
                Assert.That(reopened.Read("event").Single().Name, Is.EqualTo("图片.jpg"));
                Assert.That(reopened.Read("other"), Is.Empty);
                reopened.Save("event", new List<ManagedEventAttachments.AttachmentLink>());
                Assert.That(new ManagedEventAttachments.AttachmentLinkStore(path).Read("event"), Is.Empty);
            }
            finally
            {
                if (System.IO.Directory.Exists(directory)) System.IO.Directory.Delete(directory, true);
            }
        }

        [TestCase(429, "etag", 0, true)]
        [TestCase(429, "etag", 2, true)]
        [TestCase(429, "etag", 3, false)]
        [TestCase(429, null, 0, false)]
        [TestCase(403, "etag", 0, false)]
        [TestCase(507, "etag", 0, false)]
        public void AttachmentRetryRequiresExplicitRateLimitAndConditionalVersion(int status, string etag, int seconds, bool expected)
        {
            Assert.That(CalDavDataAccess.CanRetryManagedAttachmentPost(status, etag, TimeSpan.FromSeconds(seconds)), Is.EqualTo(expected));
        }

        [Test]
        public void LossyFieldProtectionSurvivesReloadAndClearsOnlyAfterFullWrite()
        {
            var directory = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid().ToString("N"));
            var path = System.IO.Path.Combine(directory, "fields.state");
            var config = new EventMappingConfiguration { MapBody = true };
            try
            {
                var oldCalendar = new DDay.iCal.iCalendar();
                var reduced = new DDay.iCal.iCalendar();
                var reducedEvent = new DDay.iCal.Event { UID = "field-test", Description = "short" };
                reduced.Events.Add(reducedEvent);
                FieldMappingProtection.MarkOmitted(reducedEvent, "X-CDS-OMITTED-BODY");
                var store = new FieldMappingProtection(path);
                store.PrepareOutbound(reduced, oldCalendar, config);
                FieldMappingProtection.ProtectBeforeOutbound(reduced);
                FieldMappingProtection.CommitOutbound(reduced);
                var reopened = new FieldMappingProtection(path);
                Assert.That(reopened.Get(reducedEvent), Is.EqualTo(FieldMappingProtection.OutlookBody));
                var full = new DDay.iCal.iCalendar();
                var fullEvent = new DDay.iCal.Event { UID = "field-test", Description = "complete" };
                full.Events.Add(fullEvent);
                reopened.PrepareOutbound(full, reduced, config);
                FieldMappingProtection.ProtectBeforeOutbound(full);
                Assert.That(new FieldMappingProtection(path).Get(fullEvent), Is.EqualTo(FieldMappingProtection.OutlookBody));
                FieldMappingProtection.CommitOutbound(full);
                Assert.That(new FieldMappingProtection(path).Get(fullEvent), Is.Zero);
            }
            finally
            {
                if (System.IO.Directory.Exists(directory)) System.IO.Directory.Delete(directory, true);
            }
        }

        [Test]
        public void CalendarReductionRetainsCoreEventAndProtectionMarkers()
        {
            var calendar = new DDay.iCal.iCalendar();
            var start = new DateTime(2026, 12, 17, 10, 0, 0, DateTimeKind.Utc);
            var item = new DDay.iCal.Event
            {
                UID = "size-test", Summary = "meeting", Location = "Room 1",
                Start = new DDay.iCal.iCalDateTime(start), End = new DDay.iCal.iCalDateTime(start.AddHours(1)),
                Description = new string('中', 4000)
            };
            item.Properties.Add(new DDay.iCal.CalendarProperty("X-ALT-DESC", new string('h', 4000)));
            calendar.Events.Add(item);
            var serializer = new DDay.iCal.Serialization.iCalendar.iCalendarSerializer();
            var result = CalDavSynchronizer.Implementation.CalDavRepository<int>.ReduceEventPayload(calendar, serializer, 1024);
            Assert.That(Encoding.UTF8.GetByteCount(result), Is.LessThanOrEqualTo(1024));
            Assert.That(item.Description.Length, Is.GreaterThan(0));
            Assert.That(item.UID, Is.EqualTo("size-test"));
            Assert.That(item.Summary, Is.EqualTo("meeting"));
            Assert.That(item.Location, Is.EqualTo("Room 1"));
            Assert.That(item.Start.Value, Is.EqualTo(start));
            Assert.That((item.Properties["X-ALT-DESC"] != null), Is.False);
            Assert.That(FieldMappingProtection.HasBodyMarker(item), Is.True);
        }

        [Test]
        public void AttachmentRetryStateSurvivesRestartAndIsBounded()
        {
            var directory = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid().ToString("N"));
            var path = System.IO.Path.Combine(directory, "attachments.state");
            var id = new WebResourceName("/calendar/test.ics");
            var now = new DateTime(2026, 12, 17, 0, 0, 0, DateTimeKind.Utc);
            try
            {
                var store = new ManagedEventAttachments.AttachmentLinkStore(path);
                store.RecordOutcome(id, true, true, now);
                store = new ManagedEventAttachments.AttachmentLinkStore(path);
                Assert.That(store.ClaimRetry(id, true, now), Is.False);
                Assert.That(store.ClaimRetry(id, false, now.AddMinutes(1)), Is.False);
                Assert.That(store.ClaimRetry(id, true, now.AddMinutes(1)), Is.True);
                Assert.That(store.ClaimRetry(id, true, now.AddMinutes(1)), Is.False);
                Assert.That(store.TakeClaim(id, true), Is.True);
                store.RecordOutcome(id, true, true, now.AddMinutes(1));
                store.RecordOutcome(id, true, true, now.AddMinutes(6));
                store.RecordOutcome(id, true, true, now.AddMinutes(21));
                store.BeginRun();
                Assert.That(store.ClaimRetry(id, true, now.AddDays(1)), Is.False);
                store.RecordOutcome(id, true, false, now.AddDays(1));
                store.RecordOutcome(id, true, true, now.AddDays(1));
                Assert.That(store.ClaimRetry(id, true, now.AddDays(1).AddMinutes(1)), Is.True);
            }
            finally
            {
                if (System.IO.Directory.Exists(directory)) System.IO.Directory.Delete(directory, true);
            }
        }

        [Test]
        public void RemovedIcsPropertyCannotKeepProtectionActive()
        {
            var item = new DDay.iCal.Event();
            FieldMappingProtection.MarkOmitted(item, "X-CDS-OMITTED-BODY");
            item.Properties.Remove("X-CDS-OMITTED-BODY");
            Assert.That(FieldMappingProtection.HasBodyMarker(item), Is.False);
            FieldMappingProtection.MarkOmitted(item, "X-CDS-OMITTED-BODY");
            Assert.That(FieldMappingProtection.HasBodyMarker(item), Is.True);
        }

        [Test]
        public void AttachmentHashDetectsContentChanges()
        {
            Assert.That(ManagedEventAttachments.HashBytes(new byte[] {1, 2}), Is.EqualTo(ManagedEventAttachments.HashBytes(new byte[] {1, 2})));
            Assert.That(ManagedEventAttachments.HashBytes(new byte[] {1, 2}), Is.Not.EqualTo(ManagedEventAttachments.HashBytes(new byte[] {1, 3})));
        }

        [TestCase("https://cal.example.com/attachments/1", true)]
        [TestCase("https://evil.example.com/attachments/1", false)]
        [TestCase("http://cal.example.com/attachments/1", false)]
        [TestCase("https://cal.example.com:444/attachments/1", false)]
        public void AttachmentDownloadIsRestrictedToAuthenticatedOrigin(string attachmentUrl, bool expected)
        {
            Assert.That(CalDavDataAccess.IsAllowedManagedAttachmentUri(new Uri("https://cal.example.com/calendar/"), new Uri(attachmentUrl)), Is.EqualTo(expected));
        }

        [Test]
        public void AttachmentLimitsRespectByteAndCountBoundaries()
        {
            var config = new EventMappingConfiguration { MaxAttachmentKiB = 1, MaxTotalAttachmentKiB = 2, MaxAttachmentCount = 2 };
            Assert.That(ManagedEventAttachments.FitsLimits(1024, 1024, 1, config), Is.True);
            Assert.That(ManagedEventAttachments.FitsLimits(1025, 0, 0, config), Is.False);
            Assert.That(ManagedEventAttachments.FitsLimits(1024, 1025, 0, config), Is.False);
            Assert.That(ManagedEventAttachments.FitsLimits(1, 0, 2, config), Is.False);
            Assert.That(new EventMappingConfiguration().MapAttachments, Is.False);
        }

        [TestCase("cid", false, "image/jpeg", true)]
        [TestCase(null, false, "image/jpeg", false)]
        [TestCase("cid", true, "application/pdf", false)]
        public void EmbeddedImageClassification(string cid, bool hidden, string mime, bool expected)
        {
            Assert.That(ManagedEventAttachments.IsEmbedded(cid, hidden, mime), Is.EqualTo(expected));
        }

        [Test]
        public void ExistingConfigurationDefaultsToDisabled()
        {
            var serializer = new System.Xml.Serialization.XmlSerializer(typeof(EventMappingConfiguration));
            using (var reader = new System.IO.StringReader("<EventMappingConfiguration><MapAttendees>true</MapAttendees></EventMappingConfiguration>"))
            {
                var config = (EventMappingConfiguration)serializer.Deserialize(reader);
                Assert.That(config.MapAttendees, Is.True);
                Assert.That(config.MaxRecipientCount, Is.Zero);
                Assert.That(config.MaxBodyKiB, Is.Zero);
                Assert.That(config.MaxHtmlKiB, Is.Zero);
                Assert.That(config.MaxEventKiB, Is.Zero);
                Assert.That(config.SkipAttendeesCategory, Is.Empty);
                Assert.That(config.LogMappingPerformance, Is.False);
            }
        }

        [Test]
        public void NewSettingsSurviveXmlRoundTrip()
        {
            var serializer = new System.Xml.Serialization.XmlSerializer(typeof(EventMappingConfiguration));
            var config = new EventMappingConfiguration { MaxRecipientCount = 100, MaxBodyKiB = 64, MaxHtmlKiB = 128, MaxEventKiB = 512, SkipAttendeesCategory = "大培训", LogMappingPerformance = true };
            using (var writer = new System.IO.StringWriter())
            {
                serializer.Serialize(writer, config);
                using (var reader = new System.IO.StringReader(writer.ToString()))
                {
                    var actual = (EventMappingConfiguration)serializer.Deserialize(reader);
                    Assert.That(actual.MaxRecipientCount, Is.EqualTo(100));
                    Assert.That(actual.MaxBodyKiB, Is.EqualTo(64));
                    Assert.That(actual.MaxHtmlKiB, Is.EqualTo(128));
                    Assert.That(actual.MaxEventKiB, Is.EqualTo(512));
                    Assert.That(actual.SkipAttendeesCategory, Is.EqualTo("大培训"));
                    Assert.That(actual.LogMappingPerformance, Is.True);
                }
            }
        }
    }

    [TestFixture]
    public class ColorCategoryMapperFixture
    {
        private ColorCategoryMapper _mapper;
        private List<ColorCategoryMapping> _colorMappings = new List<ColorCategoryMapping>();
        private readonly Dictionary<string, OutlookCategory> _outlookCategories = new Dictionary<string, OutlookCategory>();

        [SetUp]
        public void CreateMapper()
        {
            _mapper = new ColorCategoryMapper(new TestOutlookSession(this), new TestColorMappingsDataAccess(this));
        }

        [Test, TestCaseSource(typeof(ColorMapper), nameof(ColorMapper.HtmlColorNames))]
        public void TestRoundtrip2To1(string originalhtmlColor)
        {
            var category = _mapper.MapHtmlColorToCategoryOrNull(originalhtmlColor, NullEntitySynchronizationLogger.Instance);
            var roundTrippedHtmlColor = _mapper.MapCategoryToHtmlColorOrNull(category);
            Assert.That(roundTrippedHtmlColor, Is.EqualTo(originalhtmlColor));

            // try a second roundtrip
            category = _mapper.MapHtmlColorToCategoryOrNull(originalhtmlColor, NullEntitySynchronizationLogger.Instance);
            roundTrippedHtmlColor = _mapper.MapCategoryToHtmlColorOrNull(category);
            Assert.That(roundTrippedHtmlColor, Is.EqualTo(originalhtmlColor));
        }

        [Test, TestCaseSource(nameof(GetTestRoundtrip1To2TestCases))]
        public void TestRoundtrip1To2(OlCategoryColor outlookColor)
        {
            var originalCategory = "cat1";
            _outlookCategories[originalCategory] = new OutlookCategory(originalCategory, outlookColor, OlCategoryShortcutKey.olCategoryShortcutKeyNone);
            CreateMapper();

            var htmlColor = _mapper.MapCategoryToHtmlColorOrNull(originalCategory);
            var roundTrippedCategory = _mapper.MapHtmlColorToCategoryOrNull(htmlColor, NullEntitySynchronizationLogger.Instance);
            Assert.That(roundTrippedCategory, Is.EqualTo(originalCategory));

            // try a second roundtrip
            htmlColor = _mapper.MapCategoryToHtmlColorOrNull(originalCategory);
            roundTrippedCategory = _mapper.MapHtmlColorToCategoryOrNull(htmlColor, NullEntitySynchronizationLogger.Instance);
            Assert.That(roundTrippedCategory, Is.EqualTo(originalCategory));
        }

        [TestCase("#ff0000", "red", OlCategoryColor.olCategoryColorRed)]
        [TestCase("#ff00ff", "purple", OlCategoryColor.olCategoryColorPurple)]
        public void TestRoundtrip2To1WithNonStandardHtmlColorName(string originalhtmlColor, string expectedRoundTrippedHtmlColor, OlCategoryColor expectedOutlookColor)
        {
            var category = _mapper.MapHtmlColorToCategoryOrNull(originalhtmlColor, NullEntitySynchronizationLogger.Instance);
            var roundTrippedHtmlColor = _mapper.MapCategoryToHtmlColorOrNull(category);
            Assert.That(roundTrippedHtmlColor, Is.EqualTo(expectedRoundTrippedHtmlColor));
            Assert.That(_outlookCategories[category].Color, Is.EqualTo(expectedOutlookColor));

            category = _mapper.MapHtmlColorToCategoryOrNull(originalhtmlColor, NullEntitySynchronizationLogger.Instance);
            roundTrippedHtmlColor = _mapper.MapCategoryToHtmlColorOrNull(category);
            Assert.That(roundTrippedHtmlColor, Is.EqualTo(expectedRoundTrippedHtmlColor));
            Assert.That(_outlookCategories[category].Color, Is.EqualTo(expectedOutlookColor));
        }


        static IEnumerable<OlCategoryColor> GetTestRoundtrip1To2TestCases()
        {
            return Enum.GetValues(typeof(OlCategoryColor)).Cast<OlCategoryColor>().Where(e => e != OlCategoryColor.olCategoryColorNone);
        }

        class TestColorMappingsDataAccess : IColorMappingsDataAccess
        {
            private readonly ColorCategoryMapperFixture _parent;

            public TestColorMappingsDataAccess(ColorCategoryMapperFixture parent)
            {
                _parent = parent ?? throw new ArgumentNullException(nameof(parent));
            }

            public IReadOnlyList<ColorCategoryMapping> Load()
            {
                return _parent._colorMappings;
            }

            public void Save(IEnumerable<ColorCategoryMapping> mappings)
            {
                _parent._colorMappings = mappings.ToList();
            }
        }

        class TestOutlookSession : IOutlookSession
        {
            private readonly ColorCategoryMapperFixture _parent;

            public TestOutlookSession(ColorCategoryMapperFixture parent)
            {
                _parent = parent ?? throw new ArgumentNullException(nameof(parent));
            }

            public string ApplicationVersion { get; }
            public IOutlookTimeZones TimeZones { get; }
            public StringComparer CategoryNameComparer { get; }

            public IReadOnlyCollection<OutlookCategory> GetCategories()
            {
                return _parent._outlookCategories.Values.ToArray();
            }

            public string GetCurrentUserEmailAddressOrNull()
            {
                throw new NotImplementedException();
            }

            public OutlookFolderDescriptor GetFolderDescriptorFromId(string entryId, object storeId)
            {
                throw new NotImplementedException();
            }

            public Folder GetFolderFromId(string entryId, object storeId)
            {
                throw new NotImplementedException();
            }

            public AppointmentItem GetAppointmentItemOrNull(string entryId, string expectedFolderId, string storeId)
            {
                throw new NotImplementedException();
            }

            public TaskItem GetTaskItemOrNull(string entryId, string expectedFolderId, string storeId)
            {
                throw new NotImplementedException();
            }

            public ContactItem GetContactItemOrNull(string entryId, string expectedFolderId, string storeId)
            {
                throw new NotImplementedException();
            }

            public DistListItem GetDistListItemOrNull(string entryId, string expectedFolderId, string storeId)
            {
                throw new NotImplementedException();
            }

            public AppointmentItem GetAppointmentItem(string entryId, string storeId)
            {
                throw new NotImplementedException();
            }

            public AppointmentItem GetAppointmentItem(string entryId)
            {
                throw new NotImplementedException();
            }

            public TaskItem GetTaskItem(string entryId, string storeId)
            {
                throw new NotImplementedException();
            }

            public ContactItem GetContactItem(string entryId, string storeId)
            {
                throw new NotImplementedException();
            }

            public DistListItem GetDistListItem(string entryId, string storeId)
            {
                throw new NotImplementedException();
            }

            public Recipient CreateRecipient(string recipientName)
            {
                throw new NotImplementedException();
            }

            public (CreateCategoryResult Result, string ExistingColorNameForLoggingOrNull) AddCategoryNoThrow(string name, OlCategoryColor color)
            {
                _parent._outlookCategories.Add(name, new OutlookCategory(name, color, OlCategoryShortcutKey.olCategoryShortcutKeyNone));
                return (CreateCategoryResult.Ok, null);
            }


            public void AddOrUpdateCategoryNoThrow(string name, OlCategoryColor color, bool useColor, OlCategoryShortcutKey shortcutKey, bool useShortcutKey)
            {
                throw new NotImplementedException();
            }

            public IReadOnlyDictionary<string, IReadOnlyList<OutlookFolderDescriptor>> GetFoldersByName()
            {
                throw new NotImplementedException();
            }
        }
    }
}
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
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using CalDavSynchronizer.Contracts;
using CalDavSynchronizer.DDayICalWorkaround;
using CalDavSynchronizer.Implementation.ComWrappers;
using CalDavSynchronizer.Implementation.Common;
using CalDavSynchronizer.Implementation.TimeZones;
using CalDavSynchronizer.Conversions;
using CalDavSynchronizer.DataAccess;
using CalDavSynchronizer.Utilities;
using DDay.iCal;
using GenSync.EntityMapping;
using GenSync.Logging;
using log4net;
using Microsoft.Office.Interop.Outlook;
using NodaTime;
using Exception = Microsoft.Office.Interop.Outlook.Exception;
using Period = DDay.iCal.Period;
using RecurrencePattern = DDay.iCal.RecurrencePattern;
using System.Net.Mail;

namespace CalDavSynchronizer.Implementation.Events
{
    // Transient binary sidecar; payload bytes are never stored in the calendar or logs.
    public static class ManagedEventAttachments
    {
        private sealed class Batch
        {
            public readonly List<Payload> Files = new List<Payload>();
            public bool Complete = true;
            public bool HasEmbeddedImages;
            public bool ExtractionFailed;
            public bool AttachmentOnly;
            public AttachmentLinkStore Links;
        }
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<IICalendar, Batch> Pending =
            new System.Runtime.CompilerServices.ConditionalWeakTable<IICalendar, Batch>();
        private static readonly ILog Log = LogManager.GetLogger(typeof(ManagedEventAttachments));
        private sealed class Payload
        {
            public string Name;
            public string Mime;
            public byte[] Bytes;
            public string Hash;
            public int Index;
            public bool Embedded;
        }

        public sealed class AttachmentLink
        {
            public string Id { get; set; }
            public string Hash { get; set; }
            public string Name { get; set; }
        }

        public sealed class AttachmentLinkStore
        {
            private readonly string _path;
            private readonly object _gate = new object();
            private readonly Dictionary<string, List<AttachmentLink>> _events = new Dictionary<string, List<AttachmentLink>>(StringComparer.Ordinal);
            private sealed class Retry
            {
                public int Failures;
                public DateTime NextUtc;
            }
            private readonly Dictionary<string, Retry> _retries = new Dictionary<string, Retry>(StringComparer.Ordinal);
            private readonly HashSet<string> _claims = new HashSet<string>(StringComparer.Ordinal);
            public const int MaximumRetryAttempts = 3;
            private static string RetryKey(WebResourceName id, bool outbound)
            {
                return (outbound ? "A:" : "B:") + EventKey(id.Id ?? id.OriginalAbsolutePath);
            }
            public static TimeSpan RetryDelay(int failures)
            {
                return TimeSpan.FromMinutes(failures == 1 ? 1 : failures == 2 ? 5 : 15);
            }

            public void BeginRun()
            {
                lock (_gate) _claims.Clear();
            }

            public bool ClaimRetry(WebResourceName id, bool outbound, DateTime now)
            {
                if (id == null) return false;
                lock (_gate)
                {
                    var key = RetryKey(id, outbound);
                    Retry retry;
                    return _retries.TryGetValue(key, out retry) && retry.Failures <= MaximumRetryAttempts &&
                        retry.NextUtc <= now && _claims.Add(key);
                }
            }

            public bool TakeClaim(WebResourceName id, bool outbound)
            {
                if (id == null) return false;
                lock (_gate) return _claims.Remove(RetryKey(id, outbound));
            }

            public void RecordOutcome(WebResourceName id, bool outbound, bool failed, DateTime now)
            {
                if (id == null) return;
                lock (_gate)
                {
                    var key = RetryKey(id, outbound);
                    if (failed)
                    {
                        Retry retry;
                        var count = _retries.TryGetValue(key, out retry) ? retry.Failures + 1 : 1;
                        _retries[key] = new Retry { Failures = Math.Min(count, MaximumRetryAttempts + 1), NextUtc = now + RetryDelay(count) };
                    }
                    else if (!_retries.Remove(key))
                        return;
                    WriteMetadata();
                }
            }

            public AttachmentLinkStore(string path)
            {
                _path = path;
                if (string.IsNullOrEmpty(path) || !System.IO.File.Exists(path))
                    return;
                foreach (var line in System.IO.File.ReadAllLines(path))
                {
                    var parts = line.Split('\t');
                    if (parts.Length != 4)
                        throw new System.IO.InvalidDataException("Invalid attachment link metadata.");
                    if (parts[0] == "retry")
                    {
                        int count;
                        long ticks;
                        if (!int.TryParse(parts[2], out count) || count < 1 || count > MaximumRetryAttempts + 1 ||
                            !long.TryParse(parts[3], out ticks))
                            throw new System.IO.InvalidDataException("Invalid attachment retry metadata.");
                        _retries[parts[1]] = new Retry { Failures = count, NextUtc = new DateTime(ticks, DateTimeKind.Utc) };
                        continue;
                    }
                    List<AttachmentLink> links;
                    if (!_events.TryGetValue(parts[0], out links))
                        _events.Add(parts[0], links = new List<AttachmentLink>());
                    links.Add(new AttachmentLink { Id = Decode(parts[1]), Hash = parts[2], Name = Decode(parts[3]) });
                }
            }

            private static string Encode(string value) { return Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(value ?? "")); }
            private static string Decode(string value) { return System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(value)); }
            private static string EventKey(string uid) { return HashBytes(System.Text.Encoding.UTF8.GetBytes(uid ?? "")); }
            public List<AttachmentLink> Read(string uid)
            {
                lock (_gate)
                {
                    List<AttachmentLink> values;
                    return _events.TryGetValue(EventKey(uid), out values)
                        ? values.Select(x => new AttachmentLink { Id = x.Id, Hash = x.Hash, Name = x.Name }).ToList()
                        : new List<AttachmentLink>();
                }
            }
            public void Save(string uid, List<AttachmentLink> links)
            {
                lock (_gate)
                {
                    var key = EventKey(uid);
                    if (links.Count == 0) _events.Remove(key);
                    else _events[key] = links;
                    WriteMetadata();
                }
            }

            private void WriteMetadata()
            {
                if (string.IsNullOrEmpty(_path)) return;
                var temp = _path + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    var directory = System.IO.Path.GetDirectoryName(_path);
                    if (!string.IsNullOrEmpty(directory)) System.IO.Directory.CreateDirectory(directory);
                    var lines = _events.SelectMany(e => e.Value.Select(l => e.Key + "\t" + Encode(l.Id) + "\t" + l.Hash + "\t" + Encode(l.Name)))
                        .Concat(_retries.Select(p => "retry\t" + p.Key + "\t" + p.Value.Failures.ToString(CultureInfo.InvariantCulture) + "\t" + p.Value.NextUtc.Ticks.ToString(CultureInfo.InvariantCulture)));
                    System.IO.File.WriteAllLines(temp, lines);
                    if (System.IO.File.Exists(_path)) System.IO.File.Replace(temp, _path, null);
                    else System.IO.File.Move(temp, _path);
                }
                finally
                {
                    if (System.IO.File.Exists(temp)) System.IO.File.Delete(temp);
                }
            }
        }

        public static bool CanChangeLinkedAttachment(string baselineHash, string currentTargetHash, bool completeSource)
        {
            return completeSource && !string.IsNullOrEmpty(baselineHash) &&
                string.Equals(baselineHash, currentTargetHash, StringComparison.Ordinal);
        }

        private sealed class RemoteFile
        {
            public string Id;
            public string Name;
            public string Hash;
            public byte[] Bytes;
        }

        private static string ManagedId(IAttachment attachment)
        {
            return attachment.Parameters.ContainsKey("MANAGED-ID") ? attachment.Parameters.Get("MANAGED-ID") : null;
        }

        public static bool FitsLimits(long size, long total, int count, EventMappingConfiguration config)
        {
            return size >= 0 && (config.MaxAttachmentKiB <= 0 || size <= (long)config.MaxAttachmentKiB * 1024)
                && (config.MaxTotalAttachmentKiB <= 0 || total + size <= (long)config.MaxTotalAttachmentKiB * 1024)
                && (config.MaxAttachmentCount <= 0 || count < config.MaxAttachmentCount);
        }

        public static bool IsEmbedded(string cid, bool hidden, string mime)
        {
            return (!string.IsNullOrWhiteSpace(cid) || hidden) && (mime ?? "").StartsWith("image/", StringComparison.OrdinalIgnoreCase);
        }

        public static void PreserveReferences(IEvent existing, IEvent target)
        {
            if (existing == null)
                return;
            foreach (var attachment in existing.Attachments)
                target.Attachments.Add(attachment);
        }

        private static string ReadString(Microsoft.Office.Interop.Outlook.Attachment attachment, string tag)
        {
            try
            {
                using (var accessor = GenericComObjectWrapper.Create(attachment.PropertyAccessor))
                    return Convert.ToString(accessor.Inner.GetProperty("http://schemas.microsoft.com/mapi/proptag/" + tag));
            }
            catch (COMException) { return null; }
        }

        public static void Collect(AppointmentItem source, IICalendar calendar, EventMappingConfiguration config, IEntitySynchronizationLogger logger, AttachmentLinkStore links = null)
        {
            var batch = Pending.GetOrCreateValue(calendar);
            batch.Links = links;
            var files = batch.Files;
            batch.Complete = config.MapEmbeddedImages && config.MapRegularAttachments;
            long total = 0;
            try
            {
                using (var attachments = GenericComObjectWrapper.Create(source.Attachments))
                {
                    for (int index = 1; index <= attachments.Inner.Count; index++)
                    {
                        string temporaryDirectory = null;
                        try
                        {
                            using (var wrapper = GenericComObjectWrapper.Create(attachments.Inner[index]))
                            {
                                var attachment = wrapper.Inner;
                                var mime = ReadString(attachment, "0x370E001F");
                                var cid = ReadString(attachment, "0x3712001F");
                                var hidden = false;
                                try
                                {
                                    using (var accessor = GenericComObjectWrapper.Create(attachment.PropertyAccessor))
                                        hidden = Convert.ToBoolean(accessor.Inner.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"));
                                }
                                catch (COMException) { }
                                var embedded = IsEmbedded(cid, hidden, mime);
                                if (embedded) batch.HasEmbeddedImages = true;
                                if (embedded ? !config.MapEmbeddedImages : !config.MapRegularAttachments)
                                {
                                    batch.Complete = false;
                                    continue;
                                }
                                if (!FitsLimits(attachment.Size, total, files.Count, config))
                                {
                                    batch.Complete = false;
                                    logger.LogWarning("Attachment excluded by size/count condition.");
                                    continue;
                                }
                                var name = System.IO.Path.GetFileName(attachment.FileName);
                                if (string.IsNullOrWhiteSpace(name))
                                    name = "attachment.bin";
                                // Restrict the local temporary file to a generated name.
                                temporaryDirectory = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid().ToString("N"));
                                System.IO.Directory.CreateDirectory(temporaryDirectory);
                                var path = System.IO.Path.Combine(temporaryDirectory, "payload");
                                attachment.SaveAsFile(path);
                                var size = new System.IO.FileInfo(path).Length;
                                if (!FitsLimits(size, total, files.Count, config) || size > 64L * 1024 * 1024)
                                {
                                    batch.Complete = false;
                                    logger.LogWarning("Attachment excluded by size/count or safety limit.");
                                    continue;
                                }
                                var bytes = System.IO.File.ReadAllBytes(path);
                                files.Add(new Payload { Name = name, Mime = mime, Bytes = bytes, Hash = HashBytes(bytes), Index = index, Embedded = embedded });
                                total += bytes.LongLength;
                            }
                        }
                        catch (System.Exception ex)
                        {
                            batch.Complete = false;
                            batch.ExtractionFailed = true;
                            logger.LogWarning("Could not extract Outlook attachment.", ex);
                        }
                        finally
                        {
                            if (temporaryDirectory != null)
                                try { System.IO.Directory.Delete(temporaryDirectory, true); } catch (System.Exception) { }
                        }
                    }
                }
            }
            catch (System.Exception ex)
            {
                batch.Complete = false;
                batch.ExtractionFailed = true;
                logger.LogWarning("Could not enumerate Outlook attachments.", ex);
            }
        }

        public static bool HasEmbeddedImages(IICalendar calendar)
        {
            Batch batch;
            return Pending.TryGetValue(calendar, out batch) && batch.HasEmbeddedImages;
        }

        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<IICalendar, WebResourceName> ResourceIds =
            new System.Runtime.CompilerServices.ConditionalWeakTable<IICalendar, WebResourceName>();

        public static void BindResource(IICalendar calendar, WebResourceName id)
        {
            if (id != null)
            {
                ResourceIds.Remove(calendar);
                ResourceIds.Add(calendar, id);
            }
        }

        public static WebResourceName ResourceId(IICalendar calendar)
        {
            WebResourceName id;
            return ResourceIds.TryGetValue(calendar, out id) ? id : null;
        }

        public static void MarkAttachmentOnly(IICalendar calendar)
        {
            Batch batch;
            if (Pending.TryGetValue(calendar, out batch)) batch.AttachmentOnly = true;
        }

        public static bool IsAttachmentOnly(IICalendar calendar)
        {
            Batch batch;
            return Pending.TryGetValue(calendar, out batch) && batch.AttachmentOnly;
        }

        public static bool IsTransientAttachmentFailure(System.Exception exception)
        {
            var web = exception as WebDavClientException;
            if (web != null)
            {
                int? status = (int?)web.StatusCode;
                return status == null || status == 408 || status == 412 || status == 429 ||
                    (status >= 500 && status <= 599 && status != 501 && status != 505);
            }
            return exception is CalDavSynchronizer.Implementation.WebRepositoryOverloadException ||
                exception is System.Net.Http.HttpRequestException || exception is TaskCanceledException ||
                exception is TimeoutException || exception is System.IO.IOException;
        }

        private static void RecordRetry(AttachmentLinkStore store, WebResourceName id, bool outbound, bool failed, IEntitySynchronizationLogger logger)
        {
            if (store == null || id == null) return;
            try { store.RecordOutcome(id, outbound, failed, DateTime.UtcNow); }
            catch (System.Exception ex) { Warn(logger, "Could not persist attachment retry status.", ex); }
        }

        public static bool HasPendingAttachments(IICalendar calendar)
        {
            Batch batch;
            return Pending.TryGetValue(calendar, out batch);
        }

        public static string HashBytes(byte[] bytes)
        {
            using (var sha = System.Security.Cryptography.SHA256.Create())
                return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", "");
        }

        private static string AttachmentName(IAttachment attachment)
        {
            var name = attachment.Parameters.ContainsKey("FILENAME") ? attachment.Parameters.Get("FILENAME") : null;
            if (string.IsNullOrWhiteSpace(name) && attachment.Uri != null)
                name = System.IO.Path.GetFileName(attachment.Uri.AbsolutePath);
            name = System.IO.Path.GetFileName(name ?? "attachment.bin");
            return string.IsNullOrWhiteSpace(name) ? "attachment.bin" : name;
        }

        private static bool IsManaged(IAttachment attachment)
        {
            return attachment.Uri != null && attachment.Uri.IsAbsoluteUri && attachment.Parameters.ContainsKey("MANAGED-ID");
        }

        private static void Warn(IEntitySynchronizationLogger logger, string message, System.Exception ex = null)
        {
            if (ex == null)
            {
                Log.Warn(message);
                if (logger != null) logger.LogWarning(message);
            }
            else
            {
                Log.Warn(message, ex);
                if (logger != null) logger.LogWarning(message, ex);
            }
        }

        public static async Task<GenSync.EntityVersion<WebResourceName, string>> Upload(ICalDavDataAccess access, IICalendar calendar, GenSync.EntityVersion<WebResourceName, string> result, IEntitySynchronizationLogger logger)
        {
            Batch batch;
            if (result == null || !Pending.TryGetValue(calendar, out batch))
                return result;
            Pending.Remove(calendar);
            var transport = access as CalDavDataAccess;
            if (transport == null)
            {
                if (batch.Files.Count > 0) Warn(logger, "Managed attachment transport unavailable.");
                return result;
            }
            var master = calendar.Events.FirstOrDefault(e => e.RecurrenceID == null);
            if (master == null) return result;
            var links = batch.Links == null ? new List<AttachmentLink>() : batch.Links.Read(master.UID);
            if (batch.Files.Count == 0 && links.Count == 0)
            {
                RecordRetry(batch.Links, result.Id, true, batch.ExtractionFailed, logger);
                return result;
            }
            var retryNeeded = batch.ExtractionFailed;
            try
            {
                var entities = await transport.GetEntities(new[] { result.Id });
                var actual = entities.SingleOrDefault(e => WebResourceName.Comparer.Equals(e.Id, result.Id));
                if (actual == null) throw new System.IO.IOException("Could not reload event attachments after calendar write.");
                using (var reader = new System.IO.StringReader(actual.Entity))
                {
                    var serializer = new DDay.iCal.Serialization.iCalendar.iCalendarSerializer();
                    var calendars = (iCalendarCollection)serializer.Deserialize(reader);
                    var actualMaster = calendars[0].Events.FirstOrDefault(e => e.RecurrenceID == null);
                    if (actualMaster == null || actualMaster.UID != master.UID)
                        throw new System.IO.IOException("Calendar resource changed before attachment reconciliation.");
                    master = actualMaster;
                }
            }
            catch (System.Exception ex)
            {
                Warn(logger, "Could not verify current server attachment references; attachment mutations postponed.", ex);
                RecordRetry(batch.Links, result.Id, true, IsTransientAttachmentFailure(ex), logger);
                return result;
            }
            var remoteFiles = new List<RemoteFile>();
            var unresolvedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var remoteComplete = true;
            foreach (var attachment in master.Attachments)
            {
                var name = AttachmentName(attachment);
                try
                {
                    if (!IsManaged(attachment))
                    {
                        unresolvedNames.Add(name);
                        remoteComplete = false;
                        continue;
                    }
                    var data = await transport.DownloadManagedAttachment(attachment.Uri, 64L * 1024 * 1024);
                    remoteFiles.Add(new RemoteFile { Id = ManagedId(attachment), Name = name, Hash = HashBytes(data) });
                }
                catch (System.Exception ex)
                {
                    unresolvedNames.Add(name);
                    remoteComplete = false;
                    retryNeeded |= IsTransientAttachmentFailure(ex);
                    Warn(logger, "Could not verify an existing attachment; retaining it without replacement.", ex);
                }
            }

            try
            {
                var used = new HashSet<Payload>();
                foreach (var link in links.ToArray())
                {
                    var remote = remoteFiles.SingleOrDefault(x => x.Id == link.Id);
                    if (remote == null)
                    {
                        // Missing or unverified remote data is not permission to delete local files.
                        continue;
                    }
                    var local = batch.Files.FirstOrDefault(x => !used.Contains(x) && x.Hash == link.Hash);
                    if (local != null)
                    {
                        used.Add(local);
                        if (remote.Hash != link.Hash)
                            Warn(logger, "Remote attachment has changed; preserving both sides until reverse mapping.");
                        continue;
                    }
                    var candidates = batch.Files.Where(x => !used.Contains(x) && string.Equals(x.Name, link.Name, StringComparison.OrdinalIgnoreCase)).ToArray();
                    var sharedWithException = calendar.Events.Where(e => e.RecurrenceID != null)
                        .SelectMany(e => e.Attachments).Any(a => ManagedId(a) == link.Id);
                    if (sharedWithException || !CanChangeLinkedAttachment(link.Hash, remote.Hash, batch.Complete && remoteComplete) || candidates.Length > 1)
                    {
                        foreach (var candidate in candidates) used.Add(candidate);
                        Warn(logger, "Attachment change is ambiguous or excluded; existing file retained.");
                        continue;
                    }
                    if (candidates.Length == 1)
                    {
                        local = candidates[0];
                        used.Add(local);
                        var changed = await transport.ModifyManagedAttachment(result.Id, result.Version, "attachment-update", link.Id, local.Name, local.Mime, local.Bytes);
                        result = new GenSync.EntityVersion<WebResourceName, string>(result.Id, changed.Version);
                        if (string.IsNullOrWhiteSpace(changed.ManagedId))
                            throw new System.IO.IOException("Server did not return the new Cal-Managed-ID; attachment will be reconciled from server data.");
                        link.Id = changed.ManagedId;
                        link.Hash = local.Hash;
                        link.Name = local.Name;
                        remote.Id = link.Id;
                        remote.Hash = link.Hash;
                        remote.Name = link.Name;
                    }
                    else
                    {
                        var changed = await transport.ModifyManagedAttachment(result.Id, result.Version, "attachment-remove", link.Id, null, null, null);
                        result = new GenSync.EntityVersion<WebResourceName, string>(result.Id, changed.Version);
                        links.Remove(link);
                        remoteFiles.Remove(remote);
                    }
                    if (batch.Links != null) batch.Links.Save(master.UID, links);
                }
                foreach (var local in batch.Files.Where(x => !used.Contains(x)))
                {
                    var same = remoteFiles.FirstOrDefault(x => x.Hash == local.Hash && string.Equals(x.Name, local.Name, StringComparison.OrdinalIgnoreCase));
                    if (same != null)
                    {
                        if (!links.Any(x => x.Id == same.Id))
                            links.Add(new AttachmentLink { Id = same.Id, Hash = same.Hash, Name = same.Name });
                        continue;
                    }
                    if (unresolvedNames.Contains(local.Name) || remoteFiles.Any(x => string.Equals(x.Name, local.Name, StringComparison.OrdinalIgnoreCase)))
                    {
                        Warn(logger, "Unlinked same-name attachment retained; no unsafe replacement performed.");
                        continue;
                    }
                    var changed = await transport.ModifyManagedAttachment(result.Id, result.Version, "attachment-add", null, local.Name, local.Mime, local.Bytes);
                    result = new GenSync.EntityVersion<WebResourceName, string>(result.Id, changed.Version);
                    if (string.IsNullOrWhiteSpace(changed.ManagedId))
                        throw new System.IO.IOException("Server did not return Cal-Managed-ID; attachment will be reconciled from server data.");
                    links.Add(new AttachmentLink { Id = changed.ManagedId, Hash = local.Hash, Name = local.Name });
                    remoteFiles.Add(new RemoteFile { Id = changed.ManagedId, Hash = local.Hash, Name = local.Name });
                    if (batch.Links != null) batch.Links.Save(master.UID, links);
                }
                if (batch.Links != null) batch.Links.Save(master.UID, links);
            }
            catch (System.Exception ex)
            {
                retryNeeded |= IsTransientAttachmentFailure(ex);
                Warn(logger, "Managed attachment operation failed; event retained.", ex);
                // On a concurrent edit (412), retain the old version so normal synchronization
                // still sees the remote change. Never blindly retry an ambiguous mutation.
                var web = ex as WebDavClientException;
                if (web == null || (int?)web.StatusCode != 412)
                {
                    try
                    {
                        var version = await transport.RefreshManagedAttachmentVersion(result.Id);
                        result = new GenSync.EntityVersion<WebResourceName, string>(result.Id, version);
                    }
                    catch (System.Exception refreshError)
                    {
                        retryNeeded |= IsTransientAttachmentFailure(refreshError);
                        Warn(logger, "Could not refresh event version after attachment failure.", refreshError);
                    }
                }
            }
            RecordRetry(batch.Links, result.Id, true, retryNeeded, logger);
            return result;
        }

        private sealed class PendingLinkWrite
        {
            public AttachmentLinkStore Store;
            public string Uid;
            public List<AttachmentLink> Links;
        }
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<IAppointmentItemWrapper, PendingLinkWrite> IncomingLinkWrites =
            new System.Runtime.CompilerServices.ConditionalWeakTable<IAppointmentItemWrapper, PendingLinkWrite>();

        public static void CommitIncoming(IAppointmentItemWrapper wrapper)
        {
            PendingLinkWrite pending;
            if (!IncomingLinkWrites.TryGetValue(wrapper, out pending))
                return;
            try { pending.Store.Save(pending.Uid, pending.Links); }
            catch (System.Exception ex) { Warn(null, "Could not save attachment mapping metadata.", ex); }
            finally { IncomingLinkWrites.Remove(wrapper); }
        }

        private static string SafeFileName(string name)
        {
            var invalid = System.IO.Path.GetInvalidFileNameChars();
            name = new string((name ?? "").Select(c => invalid.Contains(c) ? '_' : c).ToArray()).TrimEnd('.', ' ');
            var stem = System.IO.Path.GetFileNameWithoutExtension(name).ToUpperInvariant();
            if (string.IsNullOrWhiteSpace(name) || stem == "CON" || stem == "PRN" || stem == "AUX" ||
                stem == "NUL" || System.Text.RegularExpressions.Regex.IsMatch(stem, @"^(COM|LPT)[1-9]$"))
                return "attachment.bin";
            return name;
        }

        private static void AddLocalFile(AppointmentItem target, RemoteFile remote)
        {
            var directory = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid().ToString("N"));
            try
            {
                System.IO.Directory.CreateDirectory(directory);
                var name = SafeFileName(remote.Name);
                var path = System.IO.Path.Combine(directory, name);
                System.IO.File.WriteAllBytes(path, remote.Bytes);
                using (var attachments = GenericComObjectWrapper.Create(target.Attachments))
                using (var added = GenericComObjectWrapper.Create(attachments.Inner.Add(path, OlAttachmentType.olByValue, Type.Missing, name)))
                { }
            }
            finally
            {
                if (System.IO.Directory.Exists(directory))
                    try { System.IO.Directory.Delete(directory, true); } catch (System.Exception) { }
            }
        }

        private static bool DeleteVerifiedLocalFile(AppointmentItem target, Payload expected)
        {
            // Never remove a CID image from the original Outlook message body.
            if (expected.Embedded) return false;
            var directory = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid().ToString("N"));
            try
            {
                System.IO.Directory.CreateDirectory(directory);
                var path = System.IO.Path.Combine(directory, "verify");
                using (var attachments = GenericComObjectWrapper.Create(target.Attachments))
                {
                    // Indices can shift after a preceding removal. Locate the unique file again.
                    int found = 0;
                    for (int i = 1; i <= attachments.Inner.Count; i++)
                    {
                        using (var item = GenericComObjectWrapper.Create(attachments.Inner[i]))
                        {
                            if (!string.Equals(item.Inner.FileName, expected.Name, StringComparison.OrdinalIgnoreCase) ||
                                item.Inner.Size > 64L * 1024 * 1024 ||
                                !string.IsNullOrWhiteSpace(ReadString(item.Inner, "0x3712001F")))
                                continue;
                            if (System.IO.File.Exists(path)) System.IO.File.Delete(path);
                            item.Inner.SaveAsFile(path);
                            if (new System.IO.FileInfo(path).Length > 64L * 1024 * 1024 ||
                                HashBytes(System.IO.File.ReadAllBytes(path)) != expected.Hash)
                                continue;
                            if (found != 0) return false;
                            found = i;
                        }
                    }
                    if (found == 0) return false;
                    using (var item = GenericComObjectWrapper.Create(attachments.Inner[found]))
                        item.Inner.Delete();
                    return true;
                }
            }
            finally
            {
                if (System.IO.Directory.Exists(directory))
                    try { System.IO.Directory.Delete(directory, true); } catch (System.Exception) { }
            }
        }

        public static async Task Import(IEvent source, IAppointmentItemWrapper wrapper, EventMappingConfiguration config, CalDavDataAccess transport, IEntitySynchronizationLogger logger, AttachmentLinkStore store = null, WebResourceName resourceId = null)
        {
            if (!config.MapAttachments || !config.MapRegularAttachments || transport == null)
                return;
            var target = wrapper.Inner;
            var retryNeeded = false;
            try
            {
                var scratch = new iCalendar();
                Collect(target, scratch, config, logger);
                Batch localBatch;
                if (!Pending.TryGetValue(scratch, out localBatch))
                    localBatch = new Batch { Complete = false };
                Pending.Remove(scratch);
                var local = localBatch.Files;
                retryNeeded = localBatch.ExtractionFailed;
                var links = store == null ? new List<AttachmentLink>() : store.Read(source.UID);
                var remoteFiles = new List<RemoteFile>();
                var remoteComplete = true;
                long total = 0;
                foreach (var remote in source.Attachments)
                {
                    try
                    {
                        if (!IsManaged(remote))
                        {
                            remoteComplete = false;
                            continue;
                        }
                        var maxSingle = config.MaxAttachmentKiB > 0 ? Math.Min(64L * 1024 * 1024, (long)config.MaxAttachmentKiB * 1024) : 64L * 1024 * 1024;
                        var remaining = config.MaxTotalAttachmentKiB > 0 ? (long)config.MaxTotalAttachmentKiB * 1024 - total : maxSingle;
                        if (remaining <= 0 || !FitsLimits(0, total, remoteFiles.Count, config))
                        {
                            remoteComplete = false;
                            break;
                        }
                        var bytes = await transport.DownloadManagedAttachment(remote.Uri, Math.Min(maxSingle, remaining));
                        if (!FitsLimits(bytes.LongLength, total, remoteFiles.Count, config))
                        {
                            remoteComplete = false;
                            continue;
                        }
                        remoteFiles.Add(new RemoteFile { Id = ManagedId(remote), Name = SafeFileName(AttachmentName(remote)), Hash = HashBytes(bytes), Bytes = bytes });
                        total += bytes.LongLength;
                    }
                    catch (System.Exception ex)
                    {
                        remoteComplete = false;
                        retryNeeded |= IsTransientAttachmentFailure(ex);
                        Warn(logger, "Managed attachment download failed; existing files retained.", ex);
                    }
                }

                var used = new HashSet<RemoteFile>();
                foreach (var link in links.ToArray())
                {
                    var locals = local.Where(p => string.Equals(p.Name, link.Name, StringComparison.OrdinalIgnoreCase)).ToArray();
                    var old = locals.Length == 1 && locals[0].Hash == link.Hash ? locals[0] : null;
                    var matches = remoteFiles.Where(p => p.Id == link.Id).ToArray();
                    var remote = matches.Length == 1 ? matches[0] : null;
                    if (matches.Length > 1) remoteComplete = false;
                    if (remote == null && remoteComplete)
                    {
                        // RFC 8607 updates can allocate a new managed ID. Match a unique,
                        // unlinked replacement with the previous filename conservatively.
                        var replacements = remoteFiles.Where(p => !used.Contains(p) &&
                            !links.Any(l => l.Id == p.Id) &&
                            string.Equals(p.Name, link.Name, StringComparison.OrdinalIgnoreCase)).ToArray();
                        if (replacements.Length == 1) remote = replacements[0];
                        else if (replacements.Length > 1) remoteComplete = false;
                    }
                    if (remote != null)
                    {
                        used.Add(remote);
                        if (old != null && remote.Hash == link.Hash)
                        {
                            link.Id = remote.Id;
                            continue;
                        }
                        if (old == null || old.Embedded ||
                            !CanChangeLinkedAttachment(link.Hash, old.Hash, localBatch.Complete && remoteComplete))
                        {
                            if (remote.Hash != link.Hash)
                                Warn(logger, "Local attachment changed, excluded or embedded; remote replacement not applied.");
                            continue;
                        }
                        // Add first so a failed download/import cannot destroy the old file.
                        AddLocalFile(target, remote);
                        if (!DeleteVerifiedLocalFile(target, old))
                        {
                            Warn(logger, "Replacement added but old attachment could not be safely removed.");
                            continue;
                        }
                        local.Remove(old);
                        link.Id = remote.Id;
                        link.Hash = remote.Hash;
                        link.Name = remote.Name;
                    }
                    else if (remoteComplete && localBatch.Complete)
                    {
                        if (old != null && !old.Embedded && DeleteVerifiedLocalFile(target, old))
                        {
                            local.Remove(old);
                            links.Remove(link);
                        }
                        else if (locals.Length == 0)
                            links.Remove(link);
                        else
                            Warn(logger, "Remote attachment removed; changed or embedded Outlook attachment retained.");
                    }
                }

                foreach (var remote in remoteFiles.Where(p => !used.Contains(p)))
                {
                    if (local.Any(p => p.Hash == remote.Hash && string.Equals(p.Name, remote.Name, StringComparison.OrdinalIgnoreCase)))
                    {
                        if (!links.Any(l => l.Id == remote.Id))
                            links.Add(new AttachmentLink { Id = remote.Id, Hash = remote.Hash, Name = remote.Name });
                        continue;
                    }
                    // Unlinked collisions are never resolved by overwriting.
                    bool nameExists = false;
                    using (var attachments = GenericComObjectWrapper.Create(target.Attachments))
                    {
                        for (int i = 1; i <= attachments.Inner.Count; i++)
                            using (var item = GenericComObjectWrapper.Create(attachments.Inner[i]))
                                if (string.Equals(item.Inner.FileName, remote.Name, StringComparison.OrdinalIgnoreCase)) nameExists = true;
                    }
                    if (nameExists)
                    {
                        Warn(logger, "Unlinked same-name Outlook attachment retained.");
                        continue;
                    }
                    AddLocalFile(target, remote);
                    links.Add(new AttachmentLink { Id = remote.Id, Hash = remote.Hash, Name = remote.Name });
                }
                if (store != null)
                {
                    IncomingLinkWrites.Remove(wrapper);
                    IncomingLinkWrites.Add(wrapper, new PendingLinkWrite { Store = store, Uid = source.UID, Links = links });
                }
            }
            catch (System.Exception ex)
            {
                retryNeeded |= IsTransientAttachmentFailure(ex) || ex is COMException;
                Warn(logger, "Managed attachment import/reconciliation failed; event retained.", ex);
            }
            RecordRetry(store, resourceId, false, retryNeeded, logger);
        }

    }


    // Profile-local metadata only; no event body, recipients or attachment bytes are persisted.
    // Stored beside, rather than inside, the relation cache so clearing that cache does not
    // silently remove protection from events with stable UIDs.
    public sealed class FieldMappingProtection
    {
        public const int OutlookBody = 1;
        public const int OutlookAttendees = 2;
        public const int ServerBody = 4;
        public const int ServerAttendees = 8;
        private static readonly ILog Log = LogManager.GetLogger(typeof(FieldMappingProtection));
        private readonly string _path;
        private readonly object _gate = new object();
        private readonly Dictionary<string, int> _states = new Dictionary<string, int>(StringComparer.Ordinal);
        private sealed class Outgoing
        {
            public FieldMappingProtection Store;
            public bool MapBody;
            public bool MapAttendees;
            public HashSet<string> ServerOwnedBodies = new HashSet<string>(StringComparer.Ordinal);
        }
        private sealed class Incoming
        {
            public FieldMappingProtection Store;
            public Dictionary<string, int> Changes;
        }
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<IICalendar, Outgoing> OutgoingWrites =
            new System.Runtime.CompilerServices.ConditionalWeakTable<IICalendar, Outgoing>();
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<IEvent, Incoming> IncomingFields =
            new System.Runtime.CompilerServices.ConditionalWeakTable<IEvent, Incoming>();
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<IAppointmentItemWrapper, Incoming> IncomingWrites =
            new System.Runtime.CompilerServices.ConditionalWeakTable<IAppointmentItemWrapper, Incoming>();

        public string AttachmentMetadataPath => string.IsNullOrEmpty(_path) ? null : _path + ".attachments";

        public FieldMappingProtection(string path)
        {
            _path = path;
            if (!string.IsNullOrEmpty(path) && System.IO.File.Exists(path))
            {
                foreach (var line in System.IO.File.ReadAllLines(path))
                {
                    var parts = line.Split(' ');
                    int value;
                    if (parts.Length != 2 || !int.TryParse(parts[1], out value) || value < 1 || value > 15)
                        throw new System.IO.InvalidDataException("Invalid event field protection state.");
                    _states[parts[0]] = value;
                }
            }
        }

        private static string Key(IEvent item)
        {
            var recurrence = item.RecurrenceID == null ? "" : item.RecurrenceID.Value.ToString("o", CultureInfo.InvariantCulture);
            return ManagedEventAttachments.HashBytes(System.Text.Encoding.UTF8.GetBytes(item.UID ?? "")) + ":" +
                ManagedEventAttachments.HashBytes(System.Text.Encoding.UTF8.GetBytes(recurrence));
        }

        public int Get(IEvent item)
        {
            lock (_gate)
            {
                int value;
                return _states.TryGetValue(Key(item), out value) ? value : 0;
            }
        }

        public static int Transition(int oldState, int outlookFlag, int serverFlag, bool outlookToServer, bool lossy)
        {
            int source = outlookToServer ? outlookFlag : serverFlag;
            int destination = outlookToServer ? serverFlag : outlookFlag;
            if ((oldState & destination) != 0)
                return oldState;
            return lossy ? oldState | source : oldState & ~source;
        }

        public static void MarkOmitted(IEvent item, string property)
        {
            if (item.Properties[property] == null)
                item.Properties.Add(new CalendarProperty(property, "TRUE"));
        }

        public static bool HasProtectedFields(IICalendar calendar)
        {
            Outgoing pending;
            if (!OutgoingWrites.TryGetValue(calendar, out pending))
                return false;
            return calendar.Events.Any(item => pending.Store.Get(item) != 0 || HasBodyMarker(item) ||
                (item.Properties["X-CDS-OMITTED-ATTENDEES"] != null));
        }

        public static bool HasBodyMarker(IEvent item)
        {
            return (item.Properties["X-CDS-OMITTED-BODY"] != null) ||
                (item.Properties["X-CDS-OMITTED-RICH-BODY"] != null);
        }

        private void Persist(Dictionary<string, int> changes)
        {
            lock (_gate)
            {
                var updated = new Dictionary<string, int>(_states, StringComparer.Ordinal);
                foreach (var change in changes)
                {
                    if (change.Value == 0)
                        updated.Remove(change.Key);
                    else
                        updated[change.Key] = change.Value;
                }
                if (!string.IsNullOrEmpty(_path))
                {
                    var temp = _path + "." + Guid.NewGuid().ToString("N") + ".tmp";
                    try
                    {
                        var directory = System.IO.Path.GetDirectoryName(_path);
                        if (!string.IsNullOrEmpty(directory))
                            System.IO.Directory.CreateDirectory(directory);
                        System.IO.File.WriteAllLines(temp, updated.Select(p => p.Key + " " + p.Value.ToString(CultureInfo.InvariantCulture)));
                        if (System.IO.File.Exists(_path))
                            System.IO.File.Replace(temp, _path, null);
                        else
                            System.IO.File.Move(temp, _path);
                    }
                    finally
                    {
                        if (System.IO.File.Exists(temp))
                            System.IO.File.Delete(temp);
                    }
                }
                _states.Clear();
                foreach (var pair in updated)
                    _states.Add(pair.Key, pair.Value);
            }
        }

        public void PrepareOutbound(IICalendar calendar, IICalendar existing, EventMappingConfiguration config)
        {
            var pending = new Outgoing { Store = this, MapBody = config.MapBody, MapAttendees = config.MapAttendees };
            foreach (var item in calendar.Events)
            {
                int state = Get(item);
                var remote = existing.Events.FirstOrDefault(e => Key(e) == Key(item));
                if ((state & ServerBody) != 0 || (!pending.MapBody && (state & OutlookBody) != 0))
                {
                    pending.ServerOwnedBodies.Add(Key(item));
                    if (remote != null)
                    {
                        item.Description = remote.Description;
                        item.Properties.Remove("X-ALT-DESC");
                        if ((remote.Properties["X-ALT-DESC"] != null))
                            item.Properties.Add(remote.Properties["X-ALT-DESC"]);
                    }
                    item.Properties.Remove("X-CDS-OMITTED-BODY");
                    item.Properties.Remove("X-CDS-OMITTED-RICH-BODY");
                }
                if (((state & ServerAttendees) != 0 || (!pending.MapAttendees && (state & OutlookAttendees) != 0)) && remote != null)
                {
                    item.Attendees = remote.Attendees;
                    item.Organizer = remote.Organizer;
                    item.Properties.Remove("X-CDS-OMITTED-ATTENDEES");
                }
            }
            OutgoingWrites.Remove(calendar);
            OutgoingWrites.Add(calendar, pending);
        }

        public static bool IsServerOwnedBody(IICalendar calendar, IEvent item)
        {
            Outgoing pending;
            return OutgoingWrites.TryGetValue(calendar, out pending) && pending.ServerOwnedBodies.Contains(Key(item));
        }

        public static void ProtectBeforeOutbound(IICalendar calendar)
        {
            Outgoing pending;
            if (!OutgoingWrites.TryGetValue(calendar, out pending))
                return;
            var changes = new Dictionary<string, int>();
            foreach (var item in calendar.Events)
            {
                var state = pending.Store.Get(item);
                var next = state;
                if (pending.MapBody && HasBodyMarker(item))
                    next = Transition(next, OutlookBody, ServerBody, true, true);
                if (pending.MapAttendees && (item.Properties["X-CDS-OMITTED-ATTENDEES"] != null))
                    next = Transition(next, OutlookAttendees, ServerAttendees, true, true);
                if (next != state) changes[Key(item)] = next;
            }
            if (changes.Count > 0) pending.Store.Persist(changes);
        }

        public static void CommitOutbound(IICalendar calendar)
        {
            Outgoing pending;
            if (!OutgoingWrites.TryGetValue(calendar, out pending))
                return;
            var changes = new Dictionary<string, int>();
            foreach (var item in calendar.Events)
            {
                var state = pending.Store.Get(item);
                if (pending.MapBody)
                    state = Transition(state, OutlookBody, ServerBody, true, HasBodyMarker(item));
                if (pending.MapAttendees)
                    state = Transition(state, OutlookAttendees, ServerAttendees, true, (item.Properties["X-CDS-OMITTED-ATTENDEES"] != null));
                changes[Key(item)] = state;
            }
            pending.Store.Persist(changes);
            OutgoingWrites.Remove(calendar);
        }

        public void StageIncoming(IEvent item, int state)
        {
            IncomingFields.Remove(item);
            IncomingFields.Add(item, new Incoming { Store = this, Changes = new Dictionary<string, int> { { Key(item), state } } });
        }

        public void PrepareIncoming(IICalendar calendar, IAppointmentItemWrapper wrapper)
        {
            var changes = new Dictionary<string, int>();
            foreach (var item in calendar.Events)
            {
                Incoming incoming;
                if (IncomingFields.TryGetValue(item, out incoming))
                {
                    foreach (var pair in incoming.Changes)
                        changes[pair.Key] = pair.Value;
                    IncomingFields.Remove(item);
                }
            }
            IncomingWrites.Remove(wrapper);
            IncomingWrites.Add(wrapper, new Incoming { Store = this, Changes = changes });
        }

        public static void CommitIncoming(IAppointmentItemWrapper wrapper)
        {
            Incoming pending;
            if (!IncomingWrites.TryGetValue(wrapper, out pending))
                return;
            pending.Store.Persist(pending.Changes);
            IncomingWrites.Remove(wrapper);
        }
    }

    public class EventEntityMapper : IEntityMapper<IAppointmentItemWrapper, IICalendar, IEventSynchronizationContext>
    {
        private static readonly ILog s_logger = LogManager.GetLogger(MethodInfo.GetCurrentMethod().DeclaringType);

        private const string PR_SENDER_NAME = "http://schemas.microsoft.com/mapi/proptag/0x0C1A001E";
        private const string PR_SENDER_EMAIL_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x0C1F001E";
        private const string PR_SENT_REPRESENTING_NAME = "http://schemas.microsoft.com/mapi/proptag/0x0042001E";
        private const string PR_SENT_REPRESENTING_EMAIL_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x0065001E";
        private const string PR_SENT_REPRESENTING_ADDRTYPE = "http://schemas.microsoft.com/mapi/proptag/0x0064001E";
        private const string PR_SENDER_ADDRTYPE = "http://schemas.microsoft.com/mapi/proptag/0x0C1E001E";
        private const string PR_SENT_REPRESENTING_ENTRYID = "http://schemas.microsoft.com/mapi/proptag/0x00410102";
        private const string PR_SENDER_ENTRYID = "http://schemas.microsoft.com/mapi/proptag/0x0C190102";
        private const string PR_GLOBAL_OBJECT_ID = "http://schemas.microsoft.com/mapi/id/{6ED8DA90-450B-101B-98DA-00AA003F1305}/00030102";
        private const string PR_CLEAN_GLOBAL_OBJECT_ID = "http://schemas.microsoft.com/mapi/id/{6ED8DA90-450B-101B-98DA-00AA003F1305}/00230102";
        private const string PR_FINVITED = "http://schemas.microsoft.com/mapi/id/{00062002-0000-0000-C000-000000000046}/8229000B";

        private readonly int _outlookMajorVersion;

        private readonly string _outlookEmailAddress;
        private readonly string _serverEmailUri;
        private readonly string _localTimeZoneId;
        private readonly ITimeZone _configuredEventTimeZoneOrNull;
        private readonly EventMappingConfiguration _configuration;
        private readonly bool _allowOutboundLimits;
        private readonly ITimeZoneCache _timeZoneCache;
        private readonly IOutlookTimeZones _outlookTimeZones;
        private readonly DocumentConverter _documentConverter;
        private readonly ICalendarResourceResolver _calendarResourceResolver;
        private readonly CalDavDataAccess _managedAttachmentAccess;
        private readonly FieldMappingProtection _fieldProtection;
        private readonly ManagedEventAttachments.AttachmentLinkStore _attachmentLinks;
        public ManagedEventAttachments.AttachmentLinkStore AttachmentLinks => _attachmentLinks;

        public EventEntityMapper(
            string outlookEmailAddress,
            Uri serverEmailAddress,
            string localTimeZoneId,
            string outlookApplicationVersion,
            ITimeZoneCache timeZoneCache,
            EventMappingConfiguration configuration,
            ITimeZone configuredEventTimeZoneOrNull,
            IOutlookTimeZones outlookTimeZones,
            ICalendarResourceResolver calendarResourceResolver, bool allowOutboundLimits = false, CalDavDataAccess managedAttachmentAccess = null, FieldMappingProtection fieldProtection = null)
        {
            _calendarResourceResolver = calendarResourceResolver ?? throw new ArgumentNullException(nameof(calendarResourceResolver));
            _managedAttachmentAccess = managedAttachmentAccess;
            _fieldProtection = fieldProtection ?? new FieldMappingProtection(null);
            _attachmentLinks = new ManagedEventAttachments.AttachmentLinkStore(_fieldProtection.AttachmentMetadataPath);
            _outlookEmailAddress = outlookEmailAddress;
            _configuration = configuration;
            _allowOutboundLimits = allowOutboundLimits;
            _configuredEventTimeZoneOrNull = configuredEventTimeZoneOrNull;
            _outlookTimeZones = outlookTimeZones;
            _serverEmailUri = serverEmailAddress.ToString();
            _localTimeZoneId = localTimeZoneId;
            _timeZoneCache = timeZoneCache;
            _documentConverter = new DocumentConverter();

            string outlookMajorVersionString = outlookApplicationVersion.Split(new char[] {'.'})[0];
            _outlookMajorVersion = Convert.ToInt32(outlookMajorVersionString);
        }

        public async Task<IICalendar> Map1To2(IAppointmentItemWrapper sourceWrapper, IICalendar existingTargetCalender, IEntitySynchronizationLogger logger, IEventSynchronizationContext context)
        {
            if (_configuration.MapAttachments && _attachmentLinks.TakeClaim(ManagedEventAttachments.ResourceId(existingTargetCalender), true))
            {
                ManagedEventAttachments.Collect(sourceWrapper.Inner, existingTargetCalender, _configuration, logger, _attachmentLinks);
                ManagedEventAttachments.MarkAttachmentOnly(existingTargetCalender);
                return existingTargetCalender;
            }
            var mappingTimer = System.Diagnostics.Stopwatch.StartNew();
            var newTargetCalender = new iCalendar();

            ITimeZone startIcalTimeZone = null;
            ITimeZone endIcalTimeZone = null;

            if (!_configuration.CreateEventsInUTC)
            {
                string startTimeZoneID;
                string endTimeZoneID;

                try
                {
                    using (var startTimeZone = GenericComObjectWrapper.Create(sourceWrapper.Inner.StartTimeZone))
                    {
                        startTimeZoneID = startTimeZone.Inner.ID;
                    }

                    using (var endTimeZone = GenericComObjectWrapper.Create(sourceWrapper.Inner.EndTimeZone))
                    {
                        endTimeZoneID = endTimeZone.Inner.ID;
                    }

                    if (_configuration.UseIanaTz)
                    {
                        if (_localTimeZoneId == startTimeZoneID && _configuredEventTimeZoneOrNull != null)
                        {
                            newTargetCalender.TimeZones.Add(_configuredEventTimeZoneOrNull);
                            startIcalTimeZone = _configuredEventTimeZoneOrNull;
                        }
                        else
                        {
                            var startIanaTzId = TimeZoneMapper.WindowsToIanaOrNull(startTimeZoneID);
                            if (startIanaTzId != null)
                                startIcalTimeZone = await _timeZoneCache.GetByTzIdOrNull(startIanaTzId);
                            if (startIcalTimeZone != null)
                                newTargetCalender.TimeZones.Add(startIcalTimeZone);
                        }
                    }
                    else
                    {
                        var startTimeZoneInfo = TimeZoneInfo.FindSystemTimeZoneById(startTimeZoneID);
                        startIcalTimeZone = iCalTimeZone.FromSystemTimeZone(startTimeZoneInfo, new DateTime(1970, 1, 1), false);
                        CalendarDataPreprocessor.FixTimeZoneDSTRRules(startTimeZoneInfo, startIcalTimeZone);
                        newTargetCalender.TimeZones.Add(startIcalTimeZone);
                    }

                    if (endTimeZoneID != startTimeZoneID)
                    {
                        if (_configuration.UseIanaTz)
                        {
                            if (_localTimeZoneId == endTimeZoneID && _configuredEventTimeZoneOrNull != null)
                            {
                                newTargetCalender.TimeZones.Add(_configuredEventTimeZoneOrNull);
                                endIcalTimeZone = _configuredEventTimeZoneOrNull;
                            }
                            else
                            {
                                var endIanaTzId = TimeZoneMapper.WindowsToIanaOrNull(endTimeZoneID);
                                if (endIanaTzId != null)
                                    endIcalTimeZone = await _timeZoneCache.GetByTzIdOrNull(endIanaTzId);
                                if (endIcalTimeZone != null)
                                    newTargetCalender.TimeZones.Add(endIcalTimeZone);
                            }
                        }
                        else
                        {
                            var endTimeZoneInfo = TimeZoneInfo.FindSystemTimeZoneById(endTimeZoneID);

                            endIcalTimeZone = iCalTimeZone.FromSystemTimeZone(endTimeZoneInfo, new DateTime(1970, 1, 1), false);
                            CalendarDataPreprocessor.FixTimeZoneDSTRRules(endTimeZoneInfo, endIcalTimeZone);
                            newTargetCalender.TimeZones.Add(endIcalTimeZone);
                        }
                    }
                    else
                    {
                        endIcalTimeZone = startIcalTimeZone;
                    }
                }
                catch (COMException ex)
                {
                    s_logger.Warn("Can't get Timezone of AppointmentItem, using UTC", ex);
                    logger.LogWarning("Can't get Timezone of AppointmentItem, using UTC");
                }
            }

            var existingTargetEvent = existingTargetCalender.Events.FirstOrDefault(e => e.RecurrenceID == null);

            var newTargetEvent = new Event();

            if (existingTargetEvent != null)
                newTargetEvent.UID = existingTargetEvent.UID;
            else if (_configuration.UseGlobalAppointmentID)
                newTargetEvent.UID = sourceWrapper.Inner.GlobalAppointmentID;

            newTargetCalender.Events.Add(newTargetEvent);
            await Map1To2(sourceWrapper.Inner, newTargetEvent, false, startIcalTimeZone, endIcalTimeZone, logger, context);

            for (int i = 0, newSequenceNumber = existingTargetCalender.Events.Count > 0 ? existingTargetCalender.Events.Max(e => e.Sequence) + 1 : 0;
                i < newTargetCalender.Events.Count;
                i++, newSequenceNumber++)
            {
                newTargetCalender.Events[i].Sequence = newSequenceNumber;
            }

            foreach (var component in newTargetCalender.Events)
            {
                var previous = existingTargetCalender.Events.FirstOrDefault(e =>
                    e.RecurrenceID == null ? component.RecurrenceID == null :
                    component.RecurrenceID != null && e.RecurrenceID.Value == component.RecurrenceID.Value);
                ManagedEventAttachments.PreserveReferences(previous, component);
            }

            if (_configuration.MapAttachments)
            {
                ManagedEventAttachments.Collect(sourceWrapper.Inner, newTargetCalender, _configuration, logger, _attachmentLinks);
                // Transporting a CID image as a regular attachment does not round-trip
                // its placement in Outlook's RTF body. Preserve the original rich body.
                if (_configuration.MapBody && ManagedEventAttachments.HasEmbeddedImages(newTargetCalender))
                    FieldMappingProtection.MarkOmitted(newTargetEvent, "X-CDS-OMITTED-RICH-BODY");
            }
            _fieldProtection.PrepareOutbound(newTargetCalender, existingTargetCalender, _configuration);
            if (_configuration.LogMappingPerformance)
                s_logger.InfoFormat("Outbound event mapping: {0} ms, components={1}", mappingTimer.ElapsedMilliseconds, newTargetCalender.Events.Count);
            return newTargetCalender;
        }

        private async Task Map1To2(AppointmentItem source, IEvent target, bool isRecurrenceException, ITimeZone startIcalTimeZone, ITimeZone endIcalTimeZone, IEntitySynchronizationLogger logger, IEventSynchronizationContext context)
        {
            if (source.AllDayEvent)
            {
                // Outlook's AllDayEvent relates to Start and not not StartUtc!!!
                target.Start = new iCalDateTime(source.Start);
                target.Start.HasTime = false;
                target.End = new iCalDateTime(source.End);
                target.End.HasTime = false;
                target.IsAllDay = true;
            }
            else
            {
                if (_configuration.CreateEventsInUTC || startIcalTimeZone == null || endIcalTimeZone == null)
                {
                    target.Start = new iCalDateTime(source.StartUTC) {IsUniversalTime = true};
                    target.DTEnd = new iCalDateTime(source.EndUTC) {IsUniversalTime = true};
                }
                else if (_configuration.UseIanaTz)
                {
                    var startInstant = Instant.FromDateTimeUtc(source.Start.ToUniversalTime());
                    var startTimeZone = DateTimeZoneProviders.Tzdb[startIcalTimeZone.TZID];
                    var zonedStart = startInstant.InZone(startTimeZone);
                    target.Start = new iCalDateTime(zonedStart.ToDateTimeUnspecified());
                    target.Start.SetTimeZone(startIcalTimeZone);
                    var endInstant = Instant.FromDateTimeUtc(source.End.ToUniversalTime());
                    var endTimeZone = DateTimeZoneProviders.Tzdb[endIcalTimeZone.TZID];
                    var zonedEnd = endInstant.InZone(endTimeZone);
                    target.End = new iCalDateTime(zonedEnd.ToDateTimeUnspecified());
                    target.End.SetTimeZone(endIcalTimeZone);
                }
                else
                {
                    target.Start = new iCalDateTime(source.StartInStartTimeZone);
                    target.Start.SetTimeZone(startIcalTimeZone);
                    target.DTEnd = new iCalDateTime(source.EndInEndTimeZone);
                    target.End.SetTimeZone(endIcalTimeZone);
                }

                target.IsAllDay = false;
            }

            target.Summary = CalendarDataPreprocessor.EncodeString(source.Subject);
            if (!string.IsNullOrEmpty(target.Summary) &&
                target.Summary.StartsWith("Cancelled: "))
                target.Status = EventStatus.Cancelled;

            target.Location = CalendarDataPreprocessor.EncodeString(source.Location);

            if (_configuration.MapBody)
            {
                var plainBody = source.Body;
                if (!_allowOutboundLimits || !ExceedsKiB(plainBody, _configuration.MaxBodyKiB))
                    target.Description = CalendarDataPreprocessor.EncodeString(plainBody);
                else
                {
                    logger.LogWarning("Oversized plain text body truncated by size policy.");
                    target.Description = CalendarDataPreprocessor.EncodeString(TruncateUtf8(plainBody, (long)_configuration.MaxBodyKiB * 1024));
                    target.Properties.Add(new CalendarProperty("X-CDS-OMITTED-BODY", "TRUE"));
                }

                if (_configuration.MapRtfBodyToXAltDesc && !string.IsNullOrEmpty(plainBody) && (!_allowOutboundLimits || !ExceedsKiB(plainBody, _configuration.MaxBodyKiB)))
                {
                    var rtfBody = source.RTFBody as byte[];
                    if (rtfBody != null && (!_allowOutboundLimits || _configuration.MaxHtmlKiB <= 0 || rtfBody.LongLength <= (long)_configuration.MaxHtmlKiB * 1024))
                    {
                        try
                        {
                            var rtfBodyString = System.Text.Encoding.Default.GetString(rtfBody);

                            var htmlBody = _documentConverter.ConvertRtfToHtml(rtfBodyString);
                            if (!string.IsNullOrEmpty(htmlBody) && (!_allowOutboundLimits || !ExceedsKiB(htmlBody, _configuration.MaxHtmlKiB)))
                            {
                                // Workaround to replace double with single quotes for attribute values since servers like SOGo remove them otherwise
                                var fixedHtmlBody = htmlBody.Replace("\"", "'");
                                var xAltDesc = new CalendarProperty("X-ALT-DESC", fixedHtmlBody);
                                xAltDesc.Parameters.Add("FMTTYPE", "text/html");
                                target.Properties.Add(xAltDesc);
                            }
                        }
                        catch (System.Exception ex)
                        {
                            s_logger.Warn("Can't convert RTFBody to html.", ex);
                            logger.LogWarning("Can't convert RTFBody to html.", ex);
                        }
                    }
                }
            }


            if (_configuration.MapBody && _configuration.MapRtfBodyToXAltDesc && _configuration.MaxHtmlKiB > 0 &&
                !string.IsNullOrEmpty(source.Body) && (target.Properties["X-ALT-DESC"] == null))
                FieldMappingProtection.MarkOmitted(target, "X-CDS-OMITTED-RICH-BODY");

            target.Priority = CommonEntityMapper.MapPriority1To2(source.Importance);


            var skipAttendees = _configuration.MapAttendees && ShouldSkipAttendees(source, logger);
            if (skipAttendees)
                target.Properties.Add(new CalendarProperty("X-CDS-OMITTED-ATTENDEES", "TRUE"));
            if (_configuration.MapAttendees && !skipAttendees)
            {
                var organizerSet = await MapAttendees1To2(source, target, logger);
                if (!organizerSet)
                    MapOrganizer1To2(source, target, logger);
            }

            if (!isRecurrenceException)
                await MapRecurrance1To2(source, target, startIcalTimeZone, endIcalTimeZone, logger, context);


            target.Class = CommonEntityMapper.MapPrivacy1To2(source.Sensitivity, _configuration.MapSensitivityPrivateToClassConfidential, _configuration.MapSensitivityPublicToDefault);

            MapReminder1To2(source, target, isRecurrenceException);

            MapCategories1To2(source, target, context);

            target.Properties.Add(MapTransparency1To2(source.BusyStatus));
            target.Properties.Add(MapBusyStatus1To2(source.BusyStatus));

            if (_configuration.MapCustomProperties || _configuration.UserDefinedCustomPropertyMappings.Length > 0)
            {
                using (var userPropertiesWrapper = GenericComObjectWrapper.Create(source.UserProperties))
                {
                    CommonEntityMapper.MapCustomProperties1To2(userPropertiesWrapper, target.Properties, _configuration.MapCustomProperties, _configuration.UserDefinedCustomPropertyMappings, logger, s_logger);
                }
            }
        }

        public static string TruncateUtf8(string value, long maxBytes)
        {
            if (value == null || maxBytes <= 0)
                return string.Empty;
            int low = 0, high = value.Length;
            while (low < high)
            {
                int mid = low + (high - low + 1) / 2;
                if (System.Text.Encoding.UTF8.GetByteCount(value.Substring(0, mid)) <= maxBytes)
                    low = mid;
                else
                    high = mid - 1;
            }
            if (low > 0 && low < value.Length && char.IsHighSurrogate(value[low - 1]))
                low--;
            return value.Substring(0, low);
        }

        public static bool ExceedsKiB(string value, int limit)
        {
            return limit > 0 && value != null && System.Text.Encoding.UTF8.GetByteCount(value) > (long)limit * 1024;
        }

        public static bool MatchesSkipCategory(string categories, string configuredCategory)
        {
            return !string.IsNullOrWhiteSpace(configuredCategory) &&
                (categories ?? "").Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                    .Any(c => string.Equals(c.Trim(), configuredCategory.Trim(), StringComparison.OrdinalIgnoreCase));
        }

        public static bool ReachesRecipientLimit(int count, int limit)
        {
            return limit > 0 && count >= limit;
        }

        private bool ShouldSkipAttendees(AppointmentItem source, IEntitySynchronizationLogger logger)
        {
            if (!_allowOutboundLimits)
                return false;
            var category = _configuration.SkipAttendeesCategory;
            if (!string.IsNullOrWhiteSpace(category) && MatchesSkipCategory(source.Categories, category))
            {
                logger.LogWarning("Organizer and attendees omitted by category policy.");
                return true;
            }
            if (_configuration.MaxRecipientCount <= 0)
                return false;
            using (var recipients = GenericComObjectWrapper.Create(source.Recipients))
            {
                var count = recipients.Inner.Count;
                if (!ReachesRecipientLimit(count, _configuration.MaxRecipientCount))
                    return false;
                logger.LogWarning("Organizer and attendees omitted by recipient count policy.");
                s_logger.InfoFormat("Outbound attendee mapping skipped: {0} recipients", count);
                return true;
            }
        }

        private static CalendarProperty MapBusyStatus1To2(OlBusyStatus value)
        {
            switch (value)
            {
                case OlBusyStatus.olTentative:
                    return new CalendarProperty("X-MICROSOFT-CDO-BUSYSTATUS", "TENTATIVE");
                case OlBusyStatus.olOutOfOffice:
                    return new CalendarProperty("X-MICROSOFT-CDO-BUSYSTATUS", "OOF");
                case OlBusyStatus.olFree:
                    return new CalendarProperty("X-MICROSOFT-CDO-BUSYSTATUS", "FREE");
                case OlBusyStatus.olWorkingElsewhere:
                    return new CalendarProperty("X-MICROSOFT-CDO-BUSYSTATUS", "WORKINGELSEWHERE");
                case OlBusyStatus.olBusy:
                default:
                    return new CalendarProperty("X-MICROSOFT-CDO-BUSYSTATUS", "BUSY");
            }
        }

        private static CalendarProperty MapTransparency1To2(OlBusyStatus value)
        {
            switch (value)
            {
                case OlBusyStatus.olBusy:
                case OlBusyStatus.olOutOfOffice:
                case OlBusyStatus.olWorkingElsewhere:
                case OlBusyStatus.olTentative:
                    return new CalendarProperty("TRANSP", "OPAQUE");
                case OlBusyStatus.olFree:
                    return new CalendarProperty("TRANSP", "TRANSPARENT");
            }

            throw new NotImplementedException(string.Format("Mapping for value '{0}' not implemented.", value));
        }


        private static OlBusyStatus MapTransparency2To1(IEvent source)
        {
            if (source.Properties.ContainsKey("X-MICROSOFT-CDO-BUSYSTATUS"))
            {
                switch (source.Properties["X-MICROSOFT-CDO-BUSYSTATUS"].Value.ToString())
                {
                    case "WORKINGELSEWHERE":
                        return OlBusyStatus.olWorkingElsewhere;
                    case "FREE":
                        return OlBusyStatus.olFree;
                    case "TENTATIVE":
                        return OlBusyStatus.olTentative;
                    case "OOF":
                        return OlBusyStatus.olOutOfOffice;
                    case "BUSY":
                    default:
                        return OlBusyStatus.olBusy;
                }
            }
            else
            {
                if (source.Transparency == TransparencyType.Transparent || source.IsAllDay && !source.Properties.ContainsKey("TRANSP"))
                    return OlBusyStatus.olFree;
                else return OlBusyStatus.olBusy;
            }
        }

        private void MapCategories1To2(AppointmentItem source, IEvent target, IEventSynchronizationContext context)
        {
            if (!string.IsNullOrEmpty(source.Categories))
            {
                var useEventCategoryAsFilter = _configuration.UseEventCategoryAsFilter;

                var sourceCategories = CommonEntityMapper.SplitCategoryString(source.Categories)
                    .Where(c => !useEventCategoryAsFilter || string.Compare(c, _configuration.EventCategory, StringComparison.OrdinalIgnoreCase) != 0);

                var wasColorAdded = false;

                foreach (var sourceCategory in sourceCategories)
                {
                    if (_configuration.MapEventColorToCategory && !wasColorAdded)
                    {
                        var htmlColor = context.MapCategoryToHtmlColorOrNull(sourceCategory);
                        if (htmlColor != null)
                        {
                            var color = new CalendarProperty("COLOR", htmlColor);
                            target.Properties.Add(color);
                            wasColorAdded = true;
                        }
                    }

                    if (!(_configuration.MapEventColorToCategory && ColorCategoryMapper.IsNameOfAutoGeneratedColorCategory(sourceCategory)))
                        target.Categories.Add(sourceCategory);
                }
            }
        }

        private void MapReminder1To2(AppointmentItem source, IEvent target, bool isRecurrenceException)
        {
            if (_configuration.MapReminder == ReminderMapping.@false)
                return;

            if (source.ReminderSet)
            {
                var reminderRelativeToStart = TimeSpan.FromMinutes(-source.ReminderMinutesBeforeStart);

                if (_configuration.MapReminder == ReminderMapping.JustUpcoming)
                {
                    if ((!source.IsRecurring || isRecurrenceException) && source.StartUTC.Add(reminderRelativeToStart) <= DateTime.UtcNow)
                        return;
                    if (source.IsRecurring && !isRecurrenceException)
                    {
                        using (var sourceRecurrencePatternWrapper = GenericComObjectWrapper.Create(source.GetRecurrencePattern()))
                        {
                            if (!sourceRecurrencePatternWrapper.Inner.NoEndDate &&
                                sourceRecurrencePatternWrapper.Inner.PatternEndDate.Add(sourceRecurrencePatternWrapper.Inner.EndTime.TimeOfDay).ToUniversalTime() <= DateTime.UtcNow)
                                return;
                        }
                    }
                }

                var trigger = new Trigger(reminderRelativeToStart);

                target.Alarms.Add(
                    new Alarm()
                    {
                        Description = "This is an event reminder"
                    }
                );
                // Fix DDay.iCal TimeSpan 0 serialization
                if (reminderRelativeToStart == TimeSpan.Zero)
                {
                    target.Alarms[0].Properties.Add(new CalendarProperty("TRIGGER", "-P0D"));
                }
                else
                {
                    target.Alarms[0].Trigger = trigger;
                }

                // Fix for google, since Google wants ACTION property DISPLAY in uppercase
                var actionProperty = new CalendarProperty("ACTION", "DISPLAY");
                target.Alarms[0].Properties.Add(actionProperty);
            }
        }


        private void MapReminder2To1(IEvent source, AppointmentItem target, bool isRecurrenceException, IEntitySynchronizationLogger logger)
        {
            if (_configuration.MapReminder == ReminderMapping.@false)
            {
                target.ReminderSet = false;
                return;
            }

            if (source.Alarms.Count == 0)
            {
                target.ReminderSet = false;
                return;
            }

            if (source.Alarms.Count > 1)
            {
                s_logger.WarnFormat("Event '{0}' contains multiple alarms. Ignoring all except first alarm with action DISPLAY.", source.UID);
            }

            var alarm = source.Alarms.FirstOrDefault(a => a.Action == AlarmAction.Display);

            if (alarm == null)
            {
                s_logger.WarnFormat("Event '{0}' contains only not supported alarm types. Ignoring alarm.", source.UID);
                target.ReminderSet = false;
                return;
            }

            if (alarm.Trigger == null)
            {
                s_logger.WarnFormat("Event '{0}' contains non RFC-conform alarm. Ignoring alarm.", source.UID);
                logger.LogWarning("Event contains non RFC-conform alarm. Ignoring alarm.");
                target.ReminderSet = false;
                return;
            }

            if (alarm.Trigger.IsRelative && (!alarm.Trigger.Duration.HasValue ||
                                             (alarm.Trigger.Related == TriggerRelation.Start && alarm.Trigger.Duration > TimeSpan.Zero) ||
                                             (alarm.Trigger.Related == TriggerRelation.End && target.EndUTC.Add(alarm.Trigger.Duration.Value) > target.StartUTC)))
            {
                s_logger.WarnFormat("Event '{0}' alarm has an invalid duration or is not before event start. Ignoring.", source.UID);
                logger.LogWarning("Alarm has an invalid duration or is not before event start. Ignoring.");
                target.ReminderSet = false;
                return;
            }

            if (target.IsRecurring && !isRecurrenceException && _configuration.MapReminder == ReminderMapping.JustUpcoming)
            {
                using (var sourceRecurrencePatternWrapper = GenericComObjectWrapper.Create(target.GetRecurrencePattern()))
                {
                    if (!sourceRecurrencePatternWrapper.Inner.NoEndDate &&
                        sourceRecurrencePatternWrapper.Inner.PatternEndDate.Add(sourceRecurrencePatternWrapper.Inner.EndTime.TimeOfDay).ToUniversalTime() <= DateTime.UtcNow)
                    {
                        target.ReminderSet = false;
                        return;
                    }
                }
            }

            if (alarm.Trigger.IsRelative && alarm.Trigger.Duration.HasValue)
            {
                if (_configuration.MapReminder == ReminderMapping.JustUpcoming &&
                    (!target.IsRecurring || isRecurrenceException) &&
                    (alarm.Trigger.Related == TriggerRelation.Start && target.StartUTC.Add(alarm.Trigger.Duration.Value) <= DateTime.UtcNow) ||
                    (alarm.Trigger.Related == TriggerRelation.End && target.EndUTC.Add(alarm.Trigger.Duration.Value) <= DateTime.UtcNow))
                {
                    target.ReminderSet = false;
                    return;
                }

                try
                {
                    target.ReminderSet = true;
                    if (alarm.Trigger.Related == TriggerRelation.Start)
                    {
                        target.ReminderMinutesBeforeStart = -(int) alarm.Trigger.Duration.Value.TotalMinutes;
                    }
                    else
                    {
                        target.ReminderMinutesBeforeStart = -(int) (alarm.Trigger.Duration.Value.TotalMinutes + target.Duration);
                    }
                }
                catch (System.Exception ex)
                {
                    s_logger.WarnFormat("Event '{0}' alarm has an invalid duration which can't be set in Outlook. {1}", source.UID, ex);
                    logger.LogWarning("Alarm has an invalid duration. Ignoring.");
                    target.ReminderSet = false;
                }
            }
            else if (alarm.Trigger.DateTime != null)
            {
                var alarmTimeUtc = alarm.Trigger.DateTime.AsUtc();
                if (_configuration.MapReminder == ReminderMapping.JustUpcoming && alarmTimeUtc < DateTime.UtcNow)
                {
                    target.ReminderSet = false;
                    return;
                }

                var alarmDuration = source.Start.UTC - alarmTimeUtc;
                if (alarmDuration >= TimeSpan.Zero)
                {
                    try
                    {
                        target.ReminderSet = true;
                        target.ReminderMinutesBeforeStart = (int) alarmDuration.TotalMinutes;
                    }
                    catch (System.Exception ex)
                    {
                        s_logger.WarnFormat("Event '{0}' alarm has an invalid duration which can't be set in Outlook. {1}", source.UID, ex);
                        logger.LogWarning("Alarm has an invalid duration. Ignoring.");
                        target.ReminderSet = false;
                    }
                }
                else
                {
                    s_logger.WarnFormat("Event '{0}' alarm is not before event start. Ignoring.", source.UID);
                    logger.LogWarning("Alarm is not before event start. Ignoring.");
                    target.ReminderSet = false;
                }
            }
        }

        private string MapParticipation1To2(OlResponseStatus value)
        {
            switch (value)
            {
                case OlResponseStatus.olResponseAccepted:
                    return "ACCEPTED";
                case OlResponseStatus.olResponseDeclined:
                    return "DECLINED";
                case OlResponseStatus.olResponseOrganized:
                    return "ACCEPTED";
                case OlResponseStatus.olResponseTentative:
                    return "TENTATIVE";
                case OlResponseStatus.olResponseNone:
                case OlResponseStatus.olResponseNotResponded:
                default:
                    return "NEEDS-ACTION";
            }
        }

        private OlResponseStatus MapParticipation2To1(string value)
        {
            switch (value)
            {
                case "NEEDS-ACTION":
                    return OlResponseStatus.olResponseNotResponded;
                case "ACCEPTED":
                    return OlResponseStatus.olResponseAccepted;
                case "DECLINED":
                    return OlResponseStatus.olResponseDeclined;
                case "TENTATIVE":
                    return OlResponseStatus.olResponseTentative;
                case "DELEGATED":
                    return OlResponseStatus.olResponseNotResponded;
                case null:
                    return OlResponseStatus.olResponseNone;
                // according to the RFC 5545 not recognized values must be treated the same way as NEEDS-ACTION
                default:
                    return OlResponseStatus.olResponseNotResponded;
            }
        }


        private OlMeetingResponse? MapParticipation2ToMeetingResponse(string value)
        {
            switch (value)
            {
                case "ACCEPTED":
                    return OlMeetingResponse.olMeetingAccepted;
                case "DECLINED":
                    return OlMeetingResponse.olMeetingDeclined;
                case "TENTATIVE":
                    return OlMeetingResponse.olMeetingTentative;
                case "NEEDS-ACTION":
                case "DELEGATED":
                // according to the RFC 5545 not recognized values must be treated the same way as NEEDS-ACTION
                default:
                    return null;
            }
        }

        private void MapOrganizer1To2(AppointmentItem source, IEvent target, IEntitySynchronizationLogger logger)
        {
            if (source.MeetingStatus != OlMeetingStatus.olNonMeeting)
            {
                using (var organizerWrapper = GenericComObjectWrapper.Create(OutlookUtility.GetEventOrganizerOrNull(source, logger, s_logger, _outlookMajorVersion)))
                {
                    if (organizerWrapper.Inner != null)
                    {
                        if (StringComparer.InvariantCultureIgnoreCase.Compare(organizerWrapper.Inner.Name, source.Organizer) == 0)
                        {
                            SetOrganizer(target, organizerWrapper.Inner, organizerWrapper.Inner.Address, logger);
                        }
                        else
                        {
                            string organizerEmail = OutlookUtility.GetSenderEmailAddressOrNull(source, logger, s_logger);
                            SetOrganizer(target, source.Organizer, organizerEmail, logger);
                        }

                        SetOrganizerSchedulingParameters(source, target, logger);
                    }
                }
            }
        }

        private void SetOrganizer(IEvent target, AddressEntry organizer, string address, IEntitySynchronizationLogger logger)
        {
            string organizerEmail = GetMailUrlOrNull(organizer, address, logger);
            Organizer targetOrganizer;
            if (_configuration.OrganizerAsDelegate && StringComparer.InvariantCultureIgnoreCase.Compare(organizerEmail, $"mailto:{_outlookEmailAddress}") == 0)
            {
                targetOrganizer = new Organizer(_serverEmailUri);
                if (organizerEmail != null) targetOrganizer.SentBy = new Uri(organizerEmail);
            }
            else
            {
                targetOrganizer = (organizerEmail != null) ? new Organizer(organizerEmail) : new Organizer();
                if (organizer != null)
                    targetOrganizer.CommonName = organizer.Name;
            }

            target.Organizer = targetOrganizer;
        }

        private void SetOrganizer(IEvent target, string organizerCN, string organizerEmail, IEntitySynchronizationLogger logger)
        {
            Organizer targetOrganizer;

            if (organizerEmail != null)
            {
                var emailAddress = $"mailto:{organizerEmail}";
                if (Uri.IsWellFormedUriString(emailAddress, UriKind.Absolute))
                {
                    if (_configuration.OrganizerAsDelegate && StringComparer.InvariantCultureIgnoreCase.Compare(organizerEmail, _outlookEmailAddress) == 0)
                    {
                        targetOrganizer = new Organizer(_serverEmailUri);
                        targetOrganizer.SentBy = new Uri(emailAddress);
                    }
                    else
                    {
                        targetOrganizer = new Organizer(emailAddress);
                        targetOrganizer.CommonName = organizerCN;
                    }
                }
                else
                {
                    s_logger.WarnFormat("Invalid email address URI {0} for organizer", organizerEmail);
                    logger.LogWarning($"Invalid email address Uri '{organizerEmail}' for organizer");
                    targetOrganizer = new Organizer();
                    targetOrganizer.CommonName = organizerCN;
                }
            }
            else
            {
                targetOrganizer = new Organizer();
                targetOrganizer.CommonName = organizerCN;
            }

            target.Organizer = targetOrganizer;
        }

        private void SetOrganizerSchedulingParameters(AppointmentItem source, IEvent target, IEntitySynchronizationLogger logger)
        {
            if (_configuration.ScheduleAgentClient)
                target.Organizer.Parameters.Add("SCHEDULE-AGENT", "CLIENT");
            if (_configuration.SendNoAppointmentNotifications)
                target.Properties.Add(new CalendarProperty("X-SOGO-SEND-APPOINTMENT-NOTIFICATIONS", "NO"));

            try
            {
                if (source.GetPropertySafe(PR_FINVITED))
                {
                    target.Organizer.Parameters.Add("SCHEDULE-STATUS", "1.1");
                }
            }
            catch (COMException ex)
            {
                s_logger.Warn("Can't access FINVITED property of appointment.", ex);
            }
        }

        private string GetMailUrlOrNull(AddressEntry addressEntry, string defaultMailAddress, IEntitySynchronizationLogger logger)
        {
            return CreateMailUriOrNull(OutlookUtility.GetEmailAdressOrNull(addressEntry, logger, s_logger) ?? defaultMailAddress, logger);
        }


        private static string CreateMailUriOrNull(string emailAddressOrNull, IEntitySynchronizationLogger logger)
        {
            if (!string.IsNullOrEmpty(emailAddressOrNull))
            {
                var emailAddressUriString = string.Format("mailto:{0}", emailAddressOrNull);
                if (!Uri.IsWellFormedUriString(emailAddressUriString, UriKind.Absolute))
                {
                    s_logger.WarnFormat("Invalid email address URI {0} for attendee.", emailAddressUriString);
                    logger.LogWarning($"Invalid email address Uri '{emailAddressUriString}' for attendee.");
                    return null;
                }

                return emailAddressUriString;
            }
            else
            {
                return null;
            }
        }

        private async Task MapRecurrance1To2(AppointmentItem source, IEvent target, ITimeZone startIcalTimeZone, ITimeZone endIcalTimeZone, IEntitySynchronizationLogger logger, IEventSynchronizationContext context)
        {
            if (source.IsRecurring)
            {
                using (var sourceRecurrencePatternWrapper = GenericComObjectWrapper.Create(source.GetRecurrencePattern()))
                {
                    var sourceRecurrencePattern = sourceRecurrencePatternWrapper.Inner;
                    IRecurrencePattern targetRecurrencePattern = new RecurrencePattern();

                    // Don't set Count if pattern has NoEndDate or invalid Occurences for some reason.
                    if (!sourceRecurrencePattern.NoEndDate && sourceRecurrencePattern.Occurrences > 0)
                    {
                        targetRecurrencePattern.Count = sourceRecurrencePattern.Occurrences;
                        //Until must not be set if count is set, since outlook always sets Occurrences
                        //but sogo wants it as utc end time of the last event not only the enddate at 0000
                        //targetRecurrencePattern.Until = sourceRecurrencePattern.PatternEndDate.Add(sourceRecurrencePattern.EndTime.TimeOfDay).ToUniversalTime();
                    }

                    if (sourceRecurrencePattern.Interval >= 1)
                    {
                        targetRecurrencePattern.Interval = (sourceRecurrencePattern.RecurrenceType == OlRecurrenceType.olRecursYearly ||
                                                            sourceRecurrencePattern.RecurrenceType == OlRecurrenceType.olRecursYearNth)
                            ? sourceRecurrencePattern.Interval / 12
                            : sourceRecurrencePattern.Interval;
                    }

                    switch (sourceRecurrencePattern.RecurrenceType)
                    {
                        case OlRecurrenceType.olRecursDaily:
                            targetRecurrencePattern.Frequency = FrequencyType.Daily;
                            break;
                        case OlRecurrenceType.olRecursWeekly:
                            targetRecurrencePattern.Frequency = FrequencyType.Weekly;
                            CommonEntityMapper.MapDayOfWeek1To2(sourceRecurrencePattern.DayOfWeekMask, targetRecurrencePattern.ByDay);
                            break;
                        case OlRecurrenceType.olRecursMonthly:
                            targetRecurrencePattern.Frequency = FrequencyType.Monthly;
                            targetRecurrencePattern.ByMonthDay.Add(sourceRecurrencePattern.DayOfMonth);
                            break;
                        case OlRecurrenceType.olRecursMonthNth:
                            targetRecurrencePattern.Frequency = FrequencyType.Monthly;

                            if (sourceRecurrencePattern.Instance == 5)
                            {
                                targetRecurrencePattern.BySetPosition.Add(-1);
                                CommonEntityMapper.MapDayOfWeek1To2(sourceRecurrencePattern.DayOfWeekMask, targetRecurrencePattern.ByDay);
                            }
                            else if (sourceRecurrencePattern.Instance > 0)
                            {
                                targetRecurrencePattern.BySetPosition.Add(sourceRecurrencePattern.Instance);
                                CommonEntityMapper.MapDayOfWeek1To2(sourceRecurrencePattern.DayOfWeekMask, targetRecurrencePattern.ByDay);
                            }
                            else
                            {
                                CommonEntityMapper.MapDayOfWeek1To2(sourceRecurrencePattern.DayOfWeekMask, targetRecurrencePattern.ByDay);
                            }

                            break;
                        case OlRecurrenceType.olRecursYearly:
                            targetRecurrencePattern.Frequency = FrequencyType.Yearly;
                            targetRecurrencePattern.ByMonthDay.Add(sourceRecurrencePattern.DayOfMonth);
                            targetRecurrencePattern.ByMonth.Add(sourceRecurrencePattern.MonthOfYear);
                            break;
                        case OlRecurrenceType.olRecursYearNth:
                            targetRecurrencePattern.Frequency = FrequencyType.Yearly;
                            if (sourceRecurrencePattern.Instance == 5)
                            {
                                targetRecurrencePattern.BySetPosition.Add(-1);
                                CommonEntityMapper.MapDayOfWeek1To2(sourceRecurrencePattern.DayOfWeekMask, targetRecurrencePattern.ByDay);
                            }
                            else if (sourceRecurrencePattern.Instance > 0)
                            {
                                targetRecurrencePattern.BySetPosition.Add(sourceRecurrencePattern.Instance);
                                CommonEntityMapper.MapDayOfWeek1To2(sourceRecurrencePattern.DayOfWeekMask, targetRecurrencePattern.ByDay);
                            }
                            else
                            {
                                CommonEntityMapper.MapDayOfWeek1To2(sourceRecurrencePattern.DayOfWeekMask, targetRecurrencePattern.ByDay);
                            }

                            targetRecurrencePattern.ByMonth.Add(sourceRecurrencePattern.MonthOfYear);
                            break;
                    }

                    target.RecurrenceRules.Add(targetRecurrencePattern);

                    Dictionary<DateTime, PeriodList> targetExceptionDatesByDate = new Dictionary<DateTime, PeriodList>();
                    HashSet<DateTime> originalOutlookDatesWithExceptions = new HashSet<DateTime>();
                    var sourceZone = DateTimeZoneProviders.Bcl.GetSystemDefault();

                    foreach (var sourceException in sourceRecurrencePattern.Exceptions.ToSafeEnumerable<Exception>())
                    {
                        if (!sourceException.Deleted)
                        {
                            // calculate Exception OriginalDate in target timezone.
                            var localExDateTime = LocalDateTime.FromDateTime(sourceException.OriginalDate);
                            var zonedExDateTime = sourceZone.AtLeniently(localExDateTime);
                            DateTime targetExDateTime;

                            if (_configuration.CreateEventsInUTC || startIcalTimeZone == null)
                            {
                                targetExDateTime = zonedExDateTime.ToDateTimeUtc();
                            }
                            else
                            {
                                var targetZone = (_configuration.UseIanaTz) ? DateTimeZoneProviders.Tzdb[startIcalTimeZone.TZID] : DateTimeZoneProviders.Bcl[startIcalTimeZone.TZID];
                                targetExDateTime = zonedExDateTime.WithZone(targetZone).LocalDateTime.ToDateTimeUnspecified();
                            }

                            originalOutlookDatesWithExceptions.Add(targetExDateTime);
                        }
                    }

                    foreach (var sourceException in sourceRecurrencePattern.Exceptions.ToSafeEnumerable<Exception>())
                    {
                        if (!sourceException.Deleted)
                        {
                            targetExceptionDatesByDate.Remove(sourceException.OriginalDate.Date);

                            try
                            {
                                using (var wrapper = new AppointmentItemWrapper(sourceException.AppointmentItem, _ => { throw new InvalidOperationException("Cannot reload exception AppointmentITem!"); }))
                                {
                                    var targetException = new Event();
                                    target.Calendar.Events.Add(targetException);
                                    targetException.UID = target.UID;
                                    await Map1To2(wrapper.Inner, targetException, true, startIcalTimeZone, endIcalTimeZone, logger, context);

                                    // Organizer must be the same for all components to avoid SameOrganizerForAllComponentsException
                                    if (target.Organizer != null)
                                        targetException.Organizer = target.Organizer;

                                    // check if new exception is already present in target
                                    // if it is found and not already present as exdate then add a new exdate to avoid 2 events
                                    var from = (wrapper.Inner.Start.Date < sourceException.OriginalDate.Date) ? wrapper.Inner.Start.Date : sourceException.OriginalDate.Date;
                                    var to = (wrapper.Inner.Start.Date > sourceException.OriginalDate.Date) ? wrapper.Inner.Start.Date.AddDays(1) : sourceException.OriginalDate.Date.AddDays(1);

                                    var targetContainsExceptionList = target.GetOccurrences(from, to);
                                    foreach (var el in targetContainsExceptionList)
                                    {
                                        if (!originalOutlookDatesWithExceptions.Contains(el.Period.StartTime.Value))
                                        {
                                            PeriodList targetExList = new PeriodList();

                                            if (!el.Period.StartTime.HasTime)
                                            {
                                                iCalDateTime exDate = new iCalDateTime(el.Period.StartTime.Date);
                                                exDate.HasTime = false;
                                                targetExList.Add(exDate);
                                                targetExList.Parameters.Add("VALUE", "DATE");
                                            }
                                            else
                                            {
                                                targetExList.Add(new iCalDateTime(el.Period.StartTime.AsUtc()) {IsUniversalTime = true});
                                            }

                                            if (!targetExceptionDatesByDate.ContainsKey(el.Period.StartTime.Date))
                                                targetExceptionDatesByDate.Add(el.Period.StartTime.Date, targetExList);
                                        }
                                    }

                                    if (source.AllDayEvent)
                                    {
                                        // Outlook's AllDayEvent relates to Start and not not StartUtc!!!
                                        targetException.RecurrenceID = new iCalDateTime(sourceException.OriginalDate);
                                        targetException.RecurrenceID.HasTime = false;
                                    }
                                    else
                                    {
                                        var localExDateTime = LocalDateTime.FromDateTime(sourceException.OriginalDate);
                                        var zonedExDateTime = sourceZone.AtLeniently(localExDateTime);

                                        // Use same value type and tzid for RECURRENCE-ID as for DTSTART to be compliant with RFC 5545
                                        // see https://tools.ietf.org/html/rfc5545#section-3.8.4.4
                                        if (_configuration.CreateEventsInUTC || startIcalTimeZone == null)
                                        {
                                            var originalDateUtc = zonedExDateTime.ToDateTimeUtc();
                                            targetException.RecurrenceID = new iCalDateTime(originalDateUtc) {IsUniversalTime = true};
                                        }
                                        else
                                        {
                                            var targetZone = (_configuration.UseIanaTz) ? DateTimeZoneProviders.Tzdb[startIcalTimeZone.TZID] : DateTimeZoneProviders.Bcl[startIcalTimeZone.TZID];
                                            var targetExDateTime = zonedExDateTime.WithZone(targetZone).LocalDateTime.ToDateTimeUnspecified();
                                            targetException.RecurrenceID = new iCalDateTime(targetExDateTime);
                                            targetException.RecurrenceID.SetTimeZone(startIcalTimeZone);
                                        }
                                    }
                                }
                            }
                            catch (COMException ex)
                            {
                                s_logger.Warn("Can't get AppointmentItem of Exception, ignoring!", ex);
                                logger.LogWarning("Can't get AppointmentItem of Exception, ignoring!", ex);
                            }
                            catch (ArgumentException x)
                            {
                                s_logger.Warn("Can't get AppointmentItem of Exception, ignoring!", x);
                                logger.LogWarning("Can't get AppointmentItem of Exception, ignoring!", x);
                            }
                        }
                        else
                        {
                            if (!originalOutlookDatesWithExceptions.Contains(sourceException.OriginalDate))
                            {
                                PeriodList targetExList = new PeriodList();

                                if (source.AllDayEvent)
                                {
                                    iCalDateTime exDate = new iCalDateTime(sourceException.OriginalDate);
                                    exDate.HasTime = false;
                                    targetExList.Add(exDate);
                                    targetExList.Parameters.Add("VALUE", "DATE");
                                }
                                else
                                {
                                    string startTimeZoneID;
                                    using (var startTimeZone = GenericComObjectWrapper.Create(source.StartTimeZone))
                                    {
                                        startTimeZoneID = startTimeZone.Inner.ID;
                                    }

                                    var timeZone = TimeZoneInfo.FindSystemTimeZoneById(startTimeZoneID);
                                    var originalDateUtc = TimeZoneInfo.ConvertTimeToUtc(sourceException.OriginalDate, timeZone);
                                    iCalDateTime exDate = new iCalDateTime(originalDateUtc.Add(source.StartInStartTimeZone.TimeOfDay)) {IsUniversalTime = true};

                                    targetExList.Add(exDate);
                                }

                                if (!targetExceptionDatesByDate.ContainsKey(sourceException.OriginalDate))
                                    targetExceptionDatesByDate.Add(sourceException.OriginalDate, targetExList);
                            }
                        }
                    }

                    target.ExceptionDates.AddRange(targetExceptionDatesByDate.Values);
                }
            }
        }

        private void MapRecurrance2To1(IEvent source, IReadOnlyCollection<IEvent> exceptions, IAppointmentItemWrapper targetWrapper, IEntitySynchronizationLogger logger, IEventSynchronizationContext context)
        {
            if (source.RecurrenceRules.Count > 0)
            {
                using (var targetRecurrencePatternWrapper = GenericComObjectWrapper.Create(targetWrapper.Inner.GetRecurrencePattern()))
                {
                    var targetRecurrencePattern = targetRecurrencePatternWrapper.Inner;
                    if (source.RecurrenceRules.Count > 1)
                    {
                        s_logger.WarnFormat("Event '{0}' contains more than one recurrence rule. Since outlook supports only one rule, all except the first one will be ignored.", source.UID);
                        logger.LogWarning("Event contains more than one recurrence rule. Since outlook supports only one rule, all except the first one will be ignored.");
                    }

                    var sourceRecurrencePattern = source.RecurrenceRules[0];

                    switch (sourceRecurrencePattern.Frequency)
                    {
                        case FrequencyType.Daily:
                            if (sourceRecurrencePattern.ByDay.Count > 0)
                            {
                                targetRecurrencePattern.RecurrenceType = OlRecurrenceType.olRecursWeekly;
                                targetRecurrencePattern.DayOfWeekMask = CommonEntityMapper.MapDayOfWeek2To1(sourceRecurrencePattern.ByDay);
                            }
                            else
                            {
                                targetRecurrencePattern.RecurrenceType = OlRecurrenceType.olRecursDaily;
                            }

                            break;
                        case FrequencyType.Weekly:
                            if (sourceRecurrencePattern.ByDay.Count > 0)
                            {
                                targetRecurrencePattern.RecurrenceType = OlRecurrenceType.olRecursWeekly;
                                targetRecurrencePattern.DayOfWeekMask = CommonEntityMapper.MapDayOfWeek2To1(sourceRecurrencePattern.ByDay);
                            }
                            else
                            {
                                targetRecurrencePattern.RecurrenceType = OlRecurrenceType.olRecursWeekly;
                            }

                            break;
                        case FrequencyType.Monthly:
                            if (sourceRecurrencePattern.ByDay.Count > 0)
                            {
                                targetRecurrencePattern.RecurrenceType = OlRecurrenceType.olRecursMonthNth;
                                if (sourceRecurrencePattern.ByWeekNo.Count > 1)
                                {
                                    s_logger.WarnFormat("Event '{0}' contains more than one week in a monthly recurrence rule. Since outlook supports only one week, all except the first one will be ignored.", source.UID);
                                    logger.LogWarning("Event contains more than one week in a monthly recurrence rule. Since outlook supports only one week, all except the first one will be ignored.");
                                }
                                else if (sourceRecurrencePattern.ByWeekNo.Count > 0)
                                {
                                    targetRecurrencePattern.Instance = sourceRecurrencePattern.ByWeekNo[0];
                                }
                                else
                                {
                                    targetRecurrencePattern.Instance = (sourceRecurrencePattern.ByDay[0].Offset >= 0) ? sourceRecurrencePattern.ByDay[0].Offset : 5;
                                }

                                if (sourceRecurrencePattern.BySetPosition.Count > 0)
                                {
                                    targetRecurrencePattern.Instance = (sourceRecurrencePattern.BySetPosition[0] >= 0) ? sourceRecurrencePattern.BySetPosition[0] : 5;
                                }

                                targetRecurrencePattern.DayOfWeekMask = CommonEntityMapper.MapDayOfWeek2To1(sourceRecurrencePattern.ByDay);
                            }
                            else if (sourceRecurrencePattern.ByMonthDay.Count > 0)
                            {
                                targetRecurrencePattern.RecurrenceType = OlRecurrenceType.olRecursMonthly;
                                if (sourceRecurrencePattern.ByMonthDay.Count > 1)
                                {
                                    s_logger.WarnFormat("Event '{0}' contains more than one days in a monthly recurrence rule. Since outlook supports only one day, all except the first one will be ignored.", source.UID);
                                    logger.LogWarning("Event contains more than one days in a monthly recurrence rule. Since outlook supports only one day, all except the first one will be ignored.");
                                }

                                try
                                {
                                    targetRecurrencePattern.DayOfMonth = sourceRecurrencePattern.ByMonthDay[0];
                                }
                                catch (COMException ex)
                                {
                                    s_logger.Warn($"Recurring event '{source.UID}' contains invalid BYMONTHDAY '{sourceRecurrencePattern.ByMonthDay[0]}', which will be ignored.", ex);
                                    logger.LogWarning($"Recurring event '{source.UID}' contains invalid BYMONTHDAY '{sourceRecurrencePattern.ByMonthDay[0]}', which will be ignored.", ex);
                                }
                            }
                            else
                            {
                                targetRecurrencePattern.RecurrenceType = OlRecurrenceType.olRecursMonthly;
                            }

                            break;
                        case FrequencyType.Yearly:
                            if (sourceRecurrencePattern.ByMonth.Count > 0 && sourceRecurrencePattern.ByWeekNo.Count > 0)
                            {
                                targetRecurrencePattern.RecurrenceType = OlRecurrenceType.olRecursYearNth;
                                if (sourceRecurrencePattern.ByMonth.Count > 1)
                                {
                                    s_logger.WarnFormat("Event '{0}' contains more than one months in a yearly recurrence rule. Since outlook supports only one month, all except the first one will be ignored.", source.UID);
                                    logger.LogWarning("Event contains more than one months in a yearly recurrence rule. Since outlook supports only one month, all except the first one will be ignored.");
                                }

                                if (sourceRecurrencePattern.ByMonth[0] < 1 || sourceRecurrencePattern.ByMonth[0] > 12)
                                {
                                    s_logger.Warn($"Recurring event '{source.UID}' contains invalid BYMONTH '{sourceRecurrencePattern.ByMonth[0]}', which will be ignored.");
                                    logger.LogWarning($"Recurring event '{source.UID}' contains invalid BYMONTH '{sourceRecurrencePattern.ByMonth[0]}', which will be ignored.");
                                }
                                else
                                    targetRecurrencePattern.MonthOfYear = sourceRecurrencePattern.ByMonth[0];

                                if (sourceRecurrencePattern.ByWeekNo.Count > 1)
                                {
                                    s_logger.WarnFormat("Event '{0}' contains more than one week in a yearly recurrence rule. Since outlook supports only one week, all except the first one will be ignored.", source.UID);
                                    logger.LogWarning("Event contains more than one week in a yearly recurrence rule. Since outlook supports only one week, all except the first one will be ignored.");
                                }

                                targetRecurrencePattern.Instance = sourceRecurrencePattern.ByWeekNo[0];

                                targetRecurrencePattern.DayOfWeekMask = CommonEntityMapper.MapDayOfWeek2To1(sourceRecurrencePattern.ByDay);
                            }
                            else if (sourceRecurrencePattern.ByMonth.Count > 0 && sourceRecurrencePattern.ByMonthDay.Count > 0)
                            {
                                targetRecurrencePattern.RecurrenceType = OlRecurrenceType.olRecursYearly;
                                if (sourceRecurrencePattern.ByMonth.Count > 1)
                                {
                                    s_logger.WarnFormat("Event '{0}' contains more than one months in a yearly recurrence rule. Since outlook supports only one month, all except the first one will be ignored.", source.UID);
                                    logger.LogWarning("Event contains more than one months in a yearly recurrence rule. Since outlook supports only one month, all except the first one will be ignored.");
                                }

                                if (sourceRecurrencePattern.ByMonth[0] != targetRecurrencePattern.MonthOfYear)
                                {
                                    if (sourceRecurrencePattern.ByMonth[0] < 1 || sourceRecurrencePattern.ByMonth[0] > 12)
                                    {
                                        s_logger.Warn($"Recurring event '{source.UID}' contains invalid BYMONTH '{sourceRecurrencePattern.ByMonth[0]}', which will be ignored.");
                                        logger.LogWarning($"Recurring event '{source.UID}' contains invalid BYMONTH '{sourceRecurrencePattern.ByMonth[0]}', which will be ignored.");
                                    }
                                    else
                                        targetRecurrencePattern.MonthOfYear = sourceRecurrencePattern.ByMonth[0];
                                }

                                if (sourceRecurrencePattern.ByMonthDay.Count > 1)
                                {
                                    s_logger.WarnFormat("Event '{0}' contains more than one days in a monthly recurrence rule. Since outlook supports only one day, all except the first one will be ignored.", source.UID);
                                    logger.LogWarning("Event contains more than one days in a monthly recurrence rule. Since outlook supports only one day, all except the first one will be ignored.");
                                }

                                if (sourceRecurrencePattern.ByMonthDay[0] != targetRecurrencePattern.DayOfMonth)
                                {
                                    try
                                    {
                                        targetRecurrencePattern.DayOfMonth = sourceRecurrencePattern.ByMonthDay[0];
                                    }
                                    catch (COMException ex)
                                    {
                                        s_logger.Warn($"Recurring event '{source.UID}' contains invalid BYMONTHDAY '{sourceRecurrencePattern.ByMonthDay[0]}', which will be ignored.", ex);
                                        logger.LogWarning($"Recurring event '{source.UID}' contains invalid BYMONTHDAY '{sourceRecurrencePattern.ByMonthDay[0]}', which will be ignored.", ex);
                                    }
                                }
                            }
                            else if (sourceRecurrencePattern.ByMonth.Count > 0 && sourceRecurrencePattern.ByDay.Count > 0)
                            {
                                targetRecurrencePattern.RecurrenceType = OlRecurrenceType.olRecursYearNth;
                                if (sourceRecurrencePattern.ByMonth.Count > 1)
                                {
                                    s_logger.WarnFormat("Event '{0}' contains more than one months in a yearly recurrence rule. Since outlook supports only one month, all except the first one will be ignored.", source.UID);
                                    logger.LogWarning("Event contains more than one months in a yearly recurrence rule. Since outlook supports only one month, all except the first one will be ignored.");
                                }

                                if (sourceRecurrencePattern.ByMonth[0] < 1 || sourceRecurrencePattern.ByMonth[0] > 12)
                                {
                                    s_logger.Warn($"Recurring event '{source.UID}' contains invalid BYMONTH '{sourceRecurrencePattern.ByMonth[0]}', which will be ignored.");
                                    logger.LogWarning($"Recurring event '{source.UID}' contains invalid BYMONTH '{sourceRecurrencePattern.ByMonth[0]}', which will be ignored.");
                                }
                                else
                                    targetRecurrencePattern.MonthOfYear = sourceRecurrencePattern.ByMonth[0];

                                targetRecurrencePattern.Instance = (sourceRecurrencePattern.ByDay[0].Offset >= 0) ? sourceRecurrencePattern.ByDay[0].Offset : 5;
                                if (sourceRecurrencePattern.BySetPosition.Count > 0)
                                {
                                    targetRecurrencePattern.Instance = (sourceRecurrencePattern.BySetPosition[0] >= 0) ? sourceRecurrencePattern.BySetPosition[0] : 5;
                                }

                                targetRecurrencePattern.DayOfWeekMask = CommonEntityMapper.MapDayOfWeek2To1(sourceRecurrencePattern.ByDay);
                            }
                            else
                            {
                                targetRecurrencePattern.RecurrenceType = OlRecurrenceType.olRecursYearly;
                            }

                            break;
                        default:
                            s_logger.WarnFormat("Recurring event '{0}' contains the Frequency '{1}', which is not supported by outlook. Ignoring recurrence rule.", source.UID, sourceRecurrencePattern.Frequency);
                            logger.LogWarning($"Recurring event contains the Frequency '{sourceRecurrencePattern.Frequency}', which is not supported by outlook. Ignoring recurrence rule.");
                            targetWrapper.Inner.ClearRecurrencePattern();
                            break;
                    }

                    try
                    {
                        targetRecurrencePattern.Interval = (targetRecurrencePattern.RecurrenceType == OlRecurrenceType.olRecursYearly ||
                                                            targetRecurrencePattern.RecurrenceType == OlRecurrenceType.olRecursYearNth)
                            ? sourceRecurrencePattern.Interval * 12
                            : sourceRecurrencePattern.Interval;
                    }
                    catch (COMException ex)
                    {
                        s_logger.Warn($"Recurring event '{source.UID}' contains the Interval '{sourceRecurrencePattern.Interval}', which is not supported by outlook. Ignoring interval.", ex);
                        logger.LogWarning($"Recurring event contains the Interval '{sourceRecurrencePattern.Interval}', which is not supported by outlook. Ignoring interval.", ex);
                    }

                    try
                    {
                        if (sourceRecurrencePattern.Count > 0)
                        {
                            targetRecurrencePattern.Occurrences = sourceRecurrencePattern.Count;
                        }
                        else if (sourceRecurrencePattern.Count == 0)
                        {
                            s_logger.Warn($"Recurring event '{source.UID}' contains COUNT=0, which is invalid. Ignoring the occurence count.");
                            logger.LogWarning($"Recurring event '{source.UID}' contains COUNT=0, which is invalid. Ignoring the occurence count.");
                        }

                        if (sourceRecurrencePattern.Until != default(DateTime))
                        {
                            targetRecurrencePattern.PatternEndDate = sourceRecurrencePattern.Until.Date >= targetRecurrencePattern.PatternStartDate
                                ? sourceRecurrencePattern.Until.Date
                                : targetRecurrencePattern.PatternStartDate;
                        }
                        else if (sourceRecurrencePattern.Count <= 0)
                        {
                            // set explicitly NoEndDate only if there is no positive COUNT and no UNTIL set
                            targetRecurrencePattern.NoEndDate = true;
                        }
                    }
                    catch (COMException ex)
                    {
                        s_logger.Warn($"Recurring event '{source.UID}' contains occurence count or end date, which is not supported by outlook. Ignoring.", ex);
                        logger.LogWarning($"Recurring event contains occurence count or end date, which is not supported by outlook. Ignoring.", ex);
                    }
                }
                // Due to limitations out outlook, the Appointment has to be saved here. Otherwise 'targetRecurrencePattern.GetOccurrence ()'
                // will throw an exception

                targetWrapper.SaveAndReload();

                using (var targetRecurrencePatternWrapper = GenericComObjectWrapper.Create(targetWrapper.Inner.GetRecurrencePattern()))
                {
                    var targetRecurrencePattern = targetRecurrencePatternWrapper.Inner;

                    if (source.ExceptionDates != null)
                    {
                        foreach (IPeriodList exdateList in source.ExceptionDates)
                        {
                            foreach (IPeriod exdate in exdateList)
                            {
                                try
                                {
                                    string startTimeZoneID;
                                    using (var startTimeZone = GenericComObjectWrapper.Create(targetWrapper.Inner.StartTimeZone))
                                    {
                                        startTimeZoneID = startTimeZone.Inner.ID;
                                    }

                                    NodaTime.DateTimeZone startZone = NodaTime.DateTimeZoneProviders.Bcl[startTimeZoneID];
                                    DateTime originalStart;

                                    if (exdate.StartTime.IsUniversalTime)
                                    {
                                        originalStart = NodaTime.Instant.FromDateTimeUtc(exdate.StartTime.Value).InZone(startZone).ToDateTimeUnspecified().Date;
                                    }
                                    else
                                    {
                                        originalStart = exdate.StartTime.Date;
                                    }

                                    var originalExDate = NodaTime.LocalDateTime.FromDateTime(originalStart.Add(targetWrapper.Inner.StartInStartTimeZone.TimeOfDay));

                                    NodaTime.ZonedDateTime zonedExDate = originalExDate.InZoneLeniently(startZone);
                                    NodaTime.ZonedDateTime localExDate = zonedExDate.WithZone(NodaTime.DateTimeZoneProviders.Bcl.GetSystemDefault());

                                    using (var wrapper = GenericComObjectWrapper.Create(targetRecurrencePattern.GetOccurrence(localExDate.ToDateTimeUnspecified())))
                                    {
                                        wrapper.Inner.Delete();
                                    }
                                }
                                catch (COMException ex)
                                {
                                    s_logger.Warn("Can't find occurence of exception, ignoring.", ex);
                                    logger.LogWarning("Can't find occurence of exception, ignoring.", ex);
                                }
                            }
                        }
                    }

                    // to prevent skipping of occurences while moving (outlook throws exception when skipping occurences), moving has to be done in two steps
                    // first move all exceptions which are preponed from earliest to latest
                    MapRecurrenceExceptions2To1(
                        exceptions.Where(e => e.Start.AsUtc() < e.RecurrenceID.Date).OrderBy(e => e.Start.AsUtc()),
                        targetWrapper,
                        targetRecurrencePattern,
                        logger,
                        context);
                    // then move all exceptions which are postponed or are not moved from last to first
                    MapRecurrenceExceptions2To1(
                        exceptions.Where(e => e.Start.AsUtc() >= e.RecurrenceID.Date).OrderByDescending(e => e.Start.AsUtc()),
                        targetWrapper,
                        targetRecurrencePattern,
                        logger,
                        context);
                    // HINT: this algorith will only prevent skipping while moving. If the final state contains skipped occurences, outlook will throw an exception anyway
                }
            }
        }

        private void MapRecurrenceExceptions2To1(
            IEnumerable<IEvent> exceptions,
            IAppointmentItemWrapper targetWrapper,
            Microsoft.Office.Interop.Outlook.RecurrencePattern targetRecurrencePattern,
            IEntitySynchronizationLogger logger,
            IEventSynchronizationContext context)
        {
            foreach (var recurranceException in exceptions)
            {
                try
                {
                    string startTimeZoneID;
                    using (var startTimeZone = GenericComObjectWrapper.Create(targetWrapper.Inner.StartTimeZone))
                    {
                        startTimeZoneID = startTimeZone.Inner.ID;
                    }

                    NodaTime.DateTimeZone startZone = NodaTime.DateTimeZoneProviders.Bcl[startTimeZoneID];
                    DateTime originalStart;

                    if (recurranceException.RecurrenceID.IsUniversalTime)
                    {
                        originalStart = NodaTime.Instant.FromDateTimeUtc(recurranceException.RecurrenceID.Value).InZone(startZone).ToDateTimeUnspecified().Date;
                    }
                    else
                    {
                        originalStart = recurranceException.RecurrenceID.Date;
                    }

                    var originalExDate = NodaTime.LocalDateTime.FromDateTime(originalStart.Add(targetWrapper.Inner.StartInStartTimeZone.TimeOfDay));
                    NodaTime.ZonedDateTime zonedExDate = originalExDate.InZoneLeniently(startZone);
                    NodaTime.ZonedDateTime localExDate = zonedExDate.WithZone(NodaTime.DateTimeZoneProviders.Bcl.GetSystemDefault());

                    var targetException = targetRecurrencePattern.GetOccurrence(localExDate.ToDateTimeUnspecified());

                    using (var exceptionWrapper = new AppointmentItemWrapper(targetException, _ => { throw new InvalidOperationException("cannot reload exception item"); }))

                    {
                        Map2To1(recurranceException, new IEvent[] { }, exceptionWrapper, true, logger, context);

                        if (_outlookMajorVersion >= 15 && recurranceException.Organizer != null &&
                            recurranceException.Attendees.Count > 0)
                        {
                            using (var pa = GenericComObjectWrapper.Create(targetException.PropertyAccessor))
                            {
                                byte[] globalId = OutlookUtility.MapUidToGlobalExceptionId(recurranceException.UID, originalStart);
                                try
                                {
                                    pa.Inner.SetProperty(PR_GLOBAL_OBJECT_ID, globalId);
                                }
                                catch (COMException ex)
                                {
                                    s_logger.Warn($"Can't set GlobalAppointmentID of meeting exception'{targetException.EntryID}'.", ex);
                                }
                            }
                        }

                        exceptionWrapper.Inner.Save();
                    }
                }
                catch (COMException ex)
                {
                    s_logger.Warn("Can't find occurence of exception or exception can't be saved, ignoring.", ex);
                    logger.LogWarning("Can't find occurence of exception or exception can't be saved, ignoring.", ex);
                }
            }
        }

        private async Task<bool> MapAttendees1To2(AppointmentItem source, IEvent target, IEntitySynchronizationLogger logger)
        {
            var organizerSet = false;
            var ownAttendeeSet = false;

            foreach (var recipient in source.Recipients.ToSafeEnumerable<Recipient>())
            {
                string recipientMailAddressOrNull = null;
                try
                {
                    if (recipient.Resolve())
                    {
                        using (var entryWrapper = GenericComObjectWrapper.Create(recipient.AddressEntry))
                        {
                            recipientMailAddressOrNull = OutlookUtility.GetEmailAdressOrNull(entryWrapper.Inner, logger, s_logger);
                        }
                    }
                }
                catch (COMException ex)
                {
                    s_logger.Warn("Can't get AddressEntry of recipient", ex);
                    logger.LogWarning("Can't get AddressEntry of recipient", ex);
                }

                var nameWithoutEmail = OutlookUtility.RemoveEmailFromName(recipient);

                if ((OlMeetingRecipientType) recipient.Type == OlMeetingRecipientType.olResource)
                {
                    var attendee = new Attendee();
                    attendee.Type = "RESOURCE";
                    attendee.ParticipationStatus = "ACCEPTED";
                    attendee.CommonName = nameWithoutEmail;
                    attendee.Role = "REQ-PARTICIPANT";

                    var resourceUri = await _calendarResourceResolver.GetResourceUriOrNull(nameWithoutEmail);

                    if (resourceUri != null)
                    {
                        attendee.Value = resourceUri;
                        if (!string.IsNullOrEmpty(recipientMailAddressOrNull))
                        {
                            attendee.Parameters.Add("EMAIL", recipientMailAddressOrNull);
                        }
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(recipient.Address))
                        {
                            var recipientMailUrl = CreateMailUriOrNull(recipientMailAddressOrNull ?? recipient.Address, logger);
                            if (recipientMailUrl != null)
                            {
                                attendee.Value = new Uri(recipientMailUrl);
                            }
                        }
                    }

                    target.Attendees.Add(attendee);
                }
                else if (!IsOwnIdentity(recipientMailAddressOrNull))
                {
                    var attendee = new Attendee();

                    if (!string.IsNullOrEmpty(recipient.Address))
                    {
                        var recipientMailUrl = CreateMailUriOrNull(recipientMailAddressOrNull ?? recipient.Address, logger);
                        if (recipientMailUrl != null)
                        {
                            attendee.Value = new Uri(recipientMailUrl);
                        }
                    }

                    attendee.ParticipationStatus = MapParticipation1To2(recipient.MeetingResponseStatus);
                    attendee.CommonName = nameWithoutEmail;
                    attendee.Role = MapAttendeeType1To2((OlMeetingRecipientType) recipient.Type);

                    attendee.RSVP = true;
                    if (_configuration.ScheduleAgentClient)
                        attendee.Parameters.Add("SCHEDULE-AGENT", "CLIENT");
                    target.Attendees.Add(attendee);
                }
                else
                {
                    if ((source.MeetingStatus == OlMeetingStatus.olMeetingReceived || source.MeetingStatus == OlMeetingStatus.olMeetingReceivedAndCanceled) && (!ownAttendeeSet))
                    {
                        var ownAttendee = new Attendee();

                        if (!string.IsNullOrEmpty(recipient.Address))
                        {
                            var recipientMailUrl = CreateMailUriOrNull(recipientMailAddressOrNull ?? recipient.Address, logger);
                            if (recipientMailUrl != null)
                            {
                                ownAttendee.Value = new Uri(recipientMailUrl);
                            }
                        }

                        ownAttendee.CommonName = nameWithoutEmail;
                        ownAttendee.ParticipationStatus = (source.MeetingStatus == OlMeetingStatus.olMeetingReceivedAndCanceled) ? "DECLINED" : MapParticipation1To2(source.ResponseStatus);
                        ownAttendee.Role = MapAttendeeType1To2((OlMeetingRecipientType) recipient.Type);
                        if (_configuration.ScheduleAgentClient)
                            ownAttendee.Parameters.Add("SCHEDULE-AGENT", "CLIENT");
                        target.Attendees.Add(ownAttendee);
                        ownAttendeeSet = true;
                    }
                }

                if (((OlMeetingRecipientType) recipient.Type) == OlMeetingRecipientType.olOrganizer)
                {
                    if (!string.IsNullOrEmpty(recipient.Address))
                    {
                        using (var entryWrapper = GenericComObjectWrapper.Create(recipient.AddressEntry))
                        {
                            SetOrganizer(target, entryWrapper.Inner, recipient.Address, logger);
                        }
                    }
                    else
                    {
                        SetOrganizer(target, recipient.Name, null, logger);
                    }

                    SetOrganizerSchedulingParameters(source, target, logger);
                    organizerSet = true;
                }
            }

            return organizerSet;
        }

        private bool IsOwnIdentity(Recipient recipient, IEntitySynchronizationLogger logger)
        {
            try
            {
                if (recipient.Resolve())
                {
                    string mailAddress;
                    using (var wrapper = GenericComObjectWrapper.Create(recipient.AddressEntry))
                        mailAddress = OutlookUtility.GetEmailAdressOrNull(wrapper.Inner, NullEntitySynchronizationLogger.Instance,
                            s_logger);
                    return IsOwnIdentity(mailAddress);
                }
                else
                    return false;
            }
            catch (COMException ex)
            {
                s_logger.Warn("Can't get AddressEntry of recipient", ex);
                logger.LogWarning("Can't get AddressEntry of recipient", ex);
                return false;
            }
        }

        private bool IsOwnIdentity(string mailAddress)
        {
            return StringComparer.InvariantCultureIgnoreCase.Compare(mailAddress, _outlookEmailAddress) == 0;
        }

        public string MapAttendeeType1To2(OlMeetingRecipientType recipientType)
        {
            switch (recipientType)
            {
                case OlMeetingRecipientType.olOptional:
                    return "OPT-PARTICIPANT";
                case OlMeetingRecipientType.olRequired:
                case OlMeetingRecipientType.olResource:
                    return "REQ-PARTICIPANT";
                case OlMeetingRecipientType.olOrganizer:
                    return "CHAIR";
            }

            throw new NotImplementedException(string.Format("Mapping for value '{0}' not implemented.", recipientType));
        }

        public OlMeetingRecipientType MapAttendeeType2To1(string recipientType)
        {
            switch (recipientType)
            {
                case null:
                case "NON-PARTICIPANT":
                case "OPT-PARTICIPANT":
                    return OlMeetingRecipientType.olOptional;
                case "REQ-PARTICIPANT":
                    return OlMeetingRecipientType.olRequired;
                case "CHAIR":
                    return OlMeetingRecipientType.olOrganizer;
                case "X-LOCATION":
                    return OlMeetingRecipientType.olResource;
                // according to the RFC 5545 unknown values must be treated as REQ-PARTICIPANT
                default:
                    return OlMeetingRecipientType.olRequired;
            }
        }


        private const int s_mailtoSchemaLength = 7; // length of "mailto:"

        public async Task<IAppointmentItemWrapper> Map2To1(IICalendar sourceCalendar, IAppointmentItemWrapper target, IEntitySynchronizationLogger logger, IEventSynchronizationContext context)
        {
            IEvent sourceMasterEvent = null;
            IReadOnlyCollection<IEvent> sourceExceptionEvents;

            var sourceEvents = sourceCalendar.Events;

            if (sourceEvents.Count == 1)
            {
                sourceMasterEvent = sourceEvents[0];
                sourceExceptionEvents = new IEvent[] { };
            }
            else
            {
                var sourceExceptionEventsList = new List<IEvent>();
                sourceExceptionEvents = sourceExceptionEventsList;

                foreach (var sourceEvent in sourceEvents)
                {
                    if (sourceEvent.RecurrenceID == null)
                        sourceMasterEvent = sourceEvent;
                    else
                        sourceExceptionEventsList.Add(sourceEvent);
                }

                // TODO
                // Maybe it is a good idea to sort the exception events here by RecurrenceId
            }

            if (sourceMasterEvent == null)
            {
                s_logger.Warn("Detected CalDav Event which contains only exceptions. Reconstructing master event.");
                logger.LogWarning("Detected CalDav Event which contains only exceptions. Reconstructing master event.");
                AddMasterEvent(sourceCalendar);
                return await Map2To1(sourceCalendar, target, logger, context);
            }

            var resourceId = ManagedEventAttachments.ResourceId(sourceCalendar);
            if (_configuration.MapAttachments && _attachmentLinks.TakeClaim(resourceId, false))
            {
                await ManagedEventAttachments.Import(sourceMasterEvent, target, _configuration, _managedAttachmentAccess, logger, _attachmentLinks, resourceId);
                return target;
            }

            // Map UID to GlobalAppointmentID for new meetings to avoid double events from Mail invites
            // only for the master Appointment and only for Outlook >= 2013
            if (target.Inner.EntryID == null && sourceMasterEvent.Organizer != null &&
                sourceMasterEvent.Attendees.Count > 0 && _outlookMajorVersion >= 15)
            {
                using (var pa = GenericComObjectWrapper.Create(target.Inner.PropertyAccessor))
                {
                    target.Inner.Save();

                    byte[] globalId = OutlookUtility.MapUidToGlobalId(sourceMasterEvent.UID);
                    try
                    {
                        pa.Inner.SetProperty(PR_GLOBAL_OBJECT_ID, globalId);
                        pa.Inner.SetProperty(PR_CLEAN_GLOBAL_OBJECT_ID, globalId);
                        target.SaveAndReload();
                    }
                    catch (COMException ex)
                    {
                        s_logger.Warn($"Can't set GlobalAppointmentID of meeting '{target.Inner.EntryID}'.", ex);
                    }
                }
            }

            var mapped = Map2To1(sourceMasterEvent, sourceExceptionEvents, target, false, logger, context);
            if (_configuration.MapAttachments)
                await ManagedEventAttachments.Import(sourceMasterEvent, mapped, _configuration, _managedAttachmentAccess, logger, _attachmentLinks, resourceId);
            _fieldProtection.PrepareIncoming(sourceCalendar, mapped);
            return mapped;
        }

        private void AddMasterEvent(IICalendar calendar)
        {
            if (calendar.Events.Count < 2)
                throw new ArgumentException("Calendar has to contain at least two events", nameof(calendar));

            var sortedEvents = calendar.Events.OrderBy(e => e.RecurrenceID).ToArray();

            var masterEvent = new Event();
            var firstException = sortedEvents[0];
            masterEvent.Start = firstException.RecurrenceID;
            masterEvent.Summary = firstException.Summary;
            masterEvent.Location = firstException.Location;
            masterEvent.Class = firstException.Class;
            masterEvent.Categories.AddRange(firstException.Categories.ToArray());
            masterEvent.Organizer = firstException.Organizer;
            masterEvent.Attendees = firstException.Attendees;
            masterEvent.UID = firstException.UID;

            var sortedExceptionsWithDistance =
                new[] {new {Event = firstException, DistanceFromMasterInDays = 0}}
                    .Union(
                        sortedEvents
                            .Zip(
                                sortedEvents.Skip(1),
                                (first, second) => new
                                {
                                    Event = second,
                                    DistanceFromMasterInDays = (int) Math.Round((second.RecurrenceID.Value - first.RecurrenceID.Value).TotalDays, MidpointRounding.AwayFromZero)
                                }))
                    .ToArray();

            var intervalInDays = GreatestCommonDivisor(sortedExceptionsWithDistance.Select(d => d.DistanceFromMasterInDays));

            var numberOfEceptions = sortedExceptionsWithDistance.Last().DistanceFromMasterInDays / intervalInDays + 1;
            masterEvent.RecurrenceRules.Add(new RecurrencePattern(FrequencyType.Daily, intervalInDays)
            {
                Count = numberOfEceptions
            });

            var exDates = new PeriodList();

            int currentExceptionIndex = 0;
            for (int occurence = 0; occurence < numberOfEceptions; occurence++)
            {
                var currentDistanceFromMasterInDays = occurence * intervalInDays;
                var originalDate = masterEvent.Start.AddDays(currentDistanceFromMasterInDays);
                if (sortedExceptionsWithDistance[currentExceptionIndex].DistanceFromMasterInDays == currentDistanceFromMasterInDays)
                {
                    // The recurrence Id has to be set, since the original value was rounded to calculate the interval
                    sortedExceptionsWithDistance[currentExceptionIndex].Event.RecurrenceID = originalDate;
                    currentExceptionIndex++;
                }
                else
                {
                    exDates.Add(new Period(originalDate));
                }
            }

            masterEvent.ExceptionDates.Add(exDates);
            calendar.Events.Add(masterEvent);
        }

        static int GreatestCommonDivisor(int a, int b)
        {
            return b == 0 ? a : GreatestCommonDivisor(b, a % b);
        }

        private static int GreatestCommonDivisor(IEnumerable<int> values)
        {
            return values.Aggregate(GreatestCommonDivisor);
        }

        private IAppointmentItemWrapper Map2To1(
            IEvent source,
            IReadOnlyCollection<IEvent> recurrenceExceptionsOrNull,
            IAppointmentItemWrapper targetWrapper,
            bool isRecurrenceException,
            IEntitySynchronizationLogger logger,
            IEventSynchronizationContext context)
        {
            if (!isRecurrenceException && targetWrapper.Inner.IsRecurring)
            {
                targetWrapper.Inner.ClearRecurrencePattern();
                targetWrapper.SaveAndReload();
            }

            if (source.IsAllDay)
            {
                targetWrapper.Inner.Start = source.Start.Value;
                if (source.End == null)
                {
                    targetWrapper.Inner.End = source.Start.Value.AddDays(1);
                }
                else if (source.End.Value <= source.Start.Value)
                {
                    s_logger.Warn("Invalid EndDate of appointment, setting to StartDate + 1 day.");
                    logger.LogWarning("Invalid EndDate of appointment, setting to StartDate + 1 day.");
                    targetWrapper.Inner.End = source.Start.Value.AddDays(1);
                }
                else
                {
                    targetWrapper.Inner.End = source.End.Value;
                }

                targetWrapper.Inner.AllDayEvent = true;
            }
            else
            {
                targetWrapper.Inner.AllDayEvent = false;

                if (!string.IsNullOrEmpty(source.Start.TZID))
                    MapTimeZone2To1(source.Start.TZID, tz => targetWrapper.Inner.StartTimeZone = tz, "set StartTimeZone of appointment", logger);

                if (source.Start.IsUniversalTime)
                {
                    targetWrapper.Inner.StartUTC = source.Start.Value;
                }
                else
                {
                    targetWrapper.Inner.StartInStartTimeZone = source.Start.Value;
                }

                if (source.DTEnd != null)
                {
                    if (!string.IsNullOrEmpty(source.DTEnd.TZID))
                        MapTimeZone2To1(source.DTEnd.TZID, tz => targetWrapper.Inner.EndTimeZone = tz, "set EndTimeZone of appointment", logger);

                    try
                    {
                        if (source.DTEnd.IsUniversalTime)
                        {
                            targetWrapper.Inner.EndUTC = source.DTEnd.Value;
                        }
                        else
                        {
                            targetWrapper.Inner.EndInEndTimeZone = source.DTEnd.Value;
                        }
                    }
                    catch (COMException ex)
                    {
                        s_logger.Warn("Invalid EndTime of appointment, setting StartTime.", ex);
                        logger.LogWarning("Invalid EndTime of appointment, setting StartTime.", ex);
                        if (source.Start.HasTime)
                        {
                            targetWrapper.Inner.EndTimeZone = targetWrapper.Inner.StartTimeZone;
                            targetWrapper.Inner.End = targetWrapper.Inner.Start;
                        }
                        else
                        {
                            targetWrapper.Inner.EndUTC = source.Start.AddDays(1).AsUtc();
                        }
                    }
                }
                else if (source.Start.HasTime)
                {
                    targetWrapper.Inner.EndTimeZone = targetWrapper.Inner.StartTimeZone;
                    targetWrapper.Inner.End = targetWrapper.Inner.Start;
                }
                else
                {
                    targetWrapper.Inner.EndUTC = source.Start.AddDays(1).AsUtc();
                }
            }

            targetWrapper.Inner.Subject = source.Summary;
            if (source.Status == EventStatus.Cancelled)
            {
                if (string.IsNullOrEmpty(targetWrapper.Inner.Subject))
                    targetWrapper.Inner.Subject = "Cancelled: ";
                else if (!targetWrapper.Inner.Subject.StartsWith("Cancelled: "))
                    targetWrapper.Inner.Subject = "Cancelled: " + targetWrapper.Inner.Subject;
            }

            targetWrapper.Inner.Location = source.Location;


            var fieldState = _fieldProtection.Get(source);
            var outlookBodyProtected = (fieldState & FieldMappingProtection.OutlookBody) != 0 || FieldMappingProtection.HasBodyMarker(source);
            var serverBodyProtected = (fieldState & FieldMappingProtection.ServerBody) != 0;
            if (_configuration.MapBody)
            {
                var localTooLarge = !serverBodyProtected && LocalBodyExceedsLimit(targetWrapper.Inner);
                var remoteTooLarge = RemoteBodyExceedsLimit(source);
                if (outlookBodyProtected || localTooLarge)
                {
                    fieldState = (fieldState & ~FieldMappingProtection.ServerBody) | FieldMappingProtection.OutlookBody;
                    logger.LogWarning("Preserving Outlook body excluded by conditional mapping.");
                }
                else if (remoteTooLarge)
                {
                    fieldState |= FieldMappingProtection.ServerBody;
                    logger.LogWarning("Preserving server body excluded by conditional mapping.");
                }
                else
                {

                    if (MapBody2To1(source, targetWrapper.Inner, logger))
                        fieldState &= ~FieldMappingProtection.ServerBody;
                    else if (_configuration.MaxHtmlKiB > 0 || serverBodyProtected)
                        fieldState |= FieldMappingProtection.ServerBody;
                }
            }
            else if (!outlookBodyProtected && !serverBodyProtected)
                MapBody2To1(source, targetWrapper.Inner, logger);

            targetWrapper.Inner.Importance = CommonEntityMapper.MapPriority2To1(source.Priority);

            var outlookAttendeesProtected = (fieldState & FieldMappingProtection.OutlookAttendees) != 0 ||
                (source.Properties["X-CDS-OMITTED-ATTENDEES"] != null);
            var serverAttendeesProtected = (fieldState & FieldMappingProtection.ServerAttendees) != 0;
            bool mapIncomingAttendees = false;
            if (_configuration.MapAttendees)
            {
                var localExcluded = !serverAttendeesProtected && ShouldSkipAttendees(targetWrapper.Inner, logger);
                var remoteExcluded = ReachesRecipientLimit(source.Attendees.Count, _configuration.MaxRecipientCount) ||
                    MatchesSkipCategory(string.Join(",", source.Categories), _configuration.SkipAttendeesCategory);
                if (outlookAttendeesProtected || localExcluded)
                    fieldState = (fieldState & ~FieldMappingProtection.ServerAttendees) | FieldMappingProtection.OutlookAttendees;
                else if (remoteExcluded)
                    fieldState |= FieldMappingProtection.ServerAttendees;
                else
                {
                    mapIncomingAttendees = true;
                    MapAttendeesAndOrganizer2To1(source, targetWrapper.Inner, logger);
                    fieldState &= ~FieldMappingProtection.ServerAttendees;
                }
            }
            _fieldProtection.StageIncoming(source, fieldState);


            if (!isRecurrenceException)
                MapRecurrance2To1(source, recurrenceExceptionsOrNull, targetWrapper, logger, context);

            if (!isRecurrenceException)
                targetWrapper.Inner.Sensitivity = CommonEntityMapper.MapPrivacy2To1(source.Class,
                    _configuration.MapClassConfidentialToSensitivityPrivate, _configuration.MapClassPublicToSensitivityPrivate);

            MapReminder2To1(source, targetWrapper.Inner, isRecurrenceException, logger);

            if (!isRecurrenceException)
                MapCategories2To1(source, targetWrapper.Inner, context, logger);

            targetWrapper.Inner.BusyStatus = MapTransparency2To1(source);

            if (_configuration.MapCustomProperties || _configuration.UserDefinedCustomPropertyMappings.Length > 0)
            {
                using (var userPropertiesWrapper = GenericComObjectWrapper.Create(targetWrapper.Inner.UserProperties))
                {
                    CommonEntityMapper.MapCustomProperties2To1(source.Properties, userPropertiesWrapper, _configuration.MapCustomProperties, _configuration.UserDefinedCustomPropertyMappings, logger, s_logger);
                }
            }

            if (mapIncomingAttendees && source.Organizer != null)
            {
                var ownSourceAttendee = source.Attendees.FirstOrDefault((a) =>
                    {
                        try
                        {
                            return StringComparer.InvariantCultureIgnoreCase.Compare(a.Value != null ? a.Value.ToString() : null, _serverEmailUri) == 0;
                        }
                        catch (UriFormatException)
                        {
                            return false;
                        }
                    }
                );

                if (source.Status == EventStatus.Cancelled)
                {
                    targetWrapper.Inner.MeetingStatus = OlMeetingStatus.olMeetingReceivedAndCanceled;
                }
                else if (ownSourceAttendee != null && targetWrapper.Inner.ResponseStatus != OlResponseStatus.olResponseOrganized && !_configuration.OrganizerAsDelegate)
                {
                    var response = MapParticipation2ToMeetingResponse(ownSourceAttendee.ParticipationStatus);

                    // show received meetings without response as tentative
                    if (response == null && !source.Properties.ContainsKey("X-MICROSOFT-CDO-BUSYSTATUS"))
                        targetWrapper.Inner.BusyStatus = OlBusyStatus.olTentative;

                    if ((response != null) && (MapParticipation2To1(ownSourceAttendee.ParticipationStatus) != targetWrapper.Inner.ResponseStatus))
                    {
                        if (response == OlMeetingResponse.olMeetingDeclined)
                        {
                            targetWrapper.Inner.MeetingStatus = OlMeetingStatus.olMeetingReceivedAndCanceled;
                        }
                        else
                        {
                            try
                            {
                                using (var newMeetingItem = GenericComObjectWrapper.Create(targetWrapper.Inner.Respond(response.Value)))
                                {
                                    var newAppointment = newMeetingItem.Inner.GetAssociatedAppointment(false);
                                    targetWrapper.Replace(newAppointment);
                                }
                            }
                            catch (System.Exception ex)
                            {
                                s_logger.Warn("Can't respond to meeting invite.", ex);
                                logger.LogWarning("Can't respond to meeting invite.", ex);
                            }
                        }
                    }
                }
            }

            return targetWrapper;
        }

        void MapTimeZone2To1(string timeZoneId, Action<Microsoft.Office.Interop.Outlook.TimeZone> actionWithMappedValue, string actionNameForLogging, IEntitySynchronizationLogger logger)
        {
            try
            {
                var timeZone = _outlookTimeZones[timeZoneId];
                if (timeZone != null)
                {
                    actionWithMappedValue(timeZone);
                }
                else
                {
                    var logMessage = $"Could not {actionNameForLogging}, because a local timezone '{timeZoneId}' did not exist";
                    s_logger.Warn(logMessage);
                    logger.LogWarning(logMessage);
                }
            }
            catch (COMException ex)
            {
                var logMessage = $"Can't {actionNameForLogging}.";
                s_logger.Warn(logMessage, ex);
                logger.LogWarning(logMessage, ex);
            }
        }

        private void MapCategories2To1(IEvent source, AppointmentItem target, IEventSynchronizationContext context, IEntitySynchronizationLogger logger)
        {
            var targetCategorySortOrderByCategory = new Dictionary<string, int>(StringComparer.InvariantCultureIgnoreCase);
            for (var i = 0; i < source.Categories.Count; i++)
                targetCategorySortOrderByCategory[source.Categories[i]] = i;

            if (_configuration.UseEventCategoryAsFilter && !_configuration.InvertEventCategoryFilter && !targetCategorySortOrderByCategory.ContainsKey(_configuration.EventCategory))
            {
                targetCategorySortOrderByCategory.Add(_configuration.EventCategory, targetCategorySortOrderByCategory.Count);
            }

            if (_configuration.MapEventColorToCategory && source.Properties.ContainsKey("COLOR"))
            {
                var htmlColor = source.Properties["COLOR"].Value.ToString();
                var category = context.MapHtmlColorToCategoryOrNull(htmlColor, logger);
                if (category != null)
                    targetCategorySortOrderByCategory[category] = -1;
            }

            target.Categories = string.Join(CultureInfo.CurrentCulture.TextInfo.ListSeparator, targetCategorySortOrderByCategory.OrderBy(e => e.Value).Select(e => e.Key));
        }

        public static bool ProtectBodyByCondition(bool omitted, string localBody, string remoteBody, int limit)
        {
            return omitted || ExceedsKiB(localBody, limit) || ExceedsKiB(remoteBody, limit);
        }

        private bool LocalBodyExceedsLimit(AppointmentItem target)
        {
            if (ExceedsKiB(target.Body, _configuration.MaxBodyKiB))
                return true;
            if (_configuration.MaxHtmlKiB <= 0)
                return false;
            var rtf = target.RTFBody as byte[];
            return rtf != null && rtf.LongLength > (long)_configuration.MaxHtmlKiB * 1024;
        }

        private bool RemoteBodyExceedsLimit(IEvent source)
        {
            return ExceedsKiB(source.Description, _configuration.MaxBodyKiB) ||
                ((source.Properties["X-ALT-DESC"] != null) &&
                 ExceedsKiB(Convert.ToString(source.Properties["X-ALT-DESC"].Value), _configuration.MaxHtmlKiB));
        }

        private bool MapBody2To1(IEvent source, AppointmentItem target, IEntitySynchronizationLogger logger)
        {
            if (_configuration.MapBody)
            {
                target.Body = source.Description;

                // check if description contains HTML tags, Google calendar uses this instead of X-ALT-DESC for formatted description
                var htmlRegex = new Regex(@"<\s*([^ >]+)[^>]*>.*?<\s*/\s*\1\s*>", RegexOptions.IgnoreCase);
                if (!string.IsNullOrEmpty(source.Description) && htmlRegex.IsMatch(source.Description))
                {
                    return SetRTFBody(source.Description, target, logger);
                }
                else if (_configuration.MapXAltDescToRtfBody && (source.Properties["X-ALT-DESC"] != null))
                {
                    var xAltDesc = source.Properties["X-ALT-DESC"];
                    if (xAltDesc.Parameters.ContainsKey("FMTTYPE") && xAltDesc.Parameters.Get("FMTTYPE").ToLowerInvariant() == "text/html" && xAltDesc.Value != null)
                    {
                        return SetRTFBody(xAltDesc.Value.ToString(), target, logger);
                    }
                }
            }
            else
            {
                target.Body = string.Empty;
            }
            return true;
        }

        private bool SetRTFBody(string sourceHtml, AppointmentItem target, IEntitySynchronizationLogger logger)
        {
            try
            {
                var rtfBodyString = _documentConverter.ConvertHtmlToRtf(sourceHtml);
                target.RTFBody = System.Text.Encoding.Default.GetBytes(rtfBodyString);
                return true;
            }
            catch (System.Exception ex)
            {
                s_logger.Warn("Can't convert description from html to RTF.", ex);
                logger.LogWarning("Can't convert description from html to RTF.", ex);
                return false;
            }
        }

        private void MapAttendeesAndOrganizer2To1(IEvent source, AppointmentItem target, IEntitySynchronizationLogger logger)
        {
            var recipientsToDispose = new HashSet<Recipient>();
            var invitationSent = false;

            try
            {
                var targetRecipientsWhichShouldRemain = new HashSet<Recipient>();
                var indexByEmailAddresses = GetOutlookRecipientsByEmailAddressesOrName(target, recipientsToDispose, logger);

                foreach (var attendee in source.Attendees)
                {
                    Recipient targetRecipient = null;

                    var attendeeEmail = string.Empty;
                    if (attendee.Parameters.ContainsKey("EMAIL"))
                    {
                        attendeeEmail = attendee.Parameters.Get("EMAIL");
                        if (!string.IsNullOrEmpty(attendeeEmail) && !attendeeEmail.StartsWith("mailto:", StringComparison.InvariantCultureIgnoreCase))
                        {
                            attendeeEmail = "mailto:" + attendeeEmail;
                        }
                    }
                    else if (attendee.Value != null && StringComparer.InvariantCultureIgnoreCase.Compare(attendee.Value.Scheme, "mailto") == 0)
                    {
                        try
                        {
                            attendeeEmail = attendee.Value.ToString();
                        }
                        catch (UriFormatException ex)
                        {
                            s_logger.Warn("Ignoring invalid Uri in attendee email.", ex);
                            logger.LogWarning("Ignoring invalid Uri in attendee email.", ex);
                        }
                    }

                    if (!string.IsNullOrEmpty(attendeeEmail))
                    {
                        if (!indexByEmailAddresses.TryGetValue(attendeeEmail, out targetRecipient))
                        {
                            if (!string.IsNullOrEmpty(attendee.CommonName))
                            {
                                try
                                {
                                    targetRecipient = target.Recipients.Add(new MailAddress(attendeeEmail.Substring(s_mailtoSchemaLength), attendee.CommonName).ToString());
                                }
                                catch (SystemException ex) when (ex is ArgumentException || ex is FormatException)
                                {
                                    s_logger.Warn("Ignoring invalid Uri in attendee email.", ex);
                                    logger.LogWarning("Ignoring invalid Uri in attendee email.", ex);
                                    targetRecipient = target.Recipients.Add(attendee.CommonName);
                                }
                            }
                            else
                            {
                                targetRecipient = target.Recipients.Add(attendeeEmail.Substring(s_mailtoSchemaLength));
                            }
                        }

                        if (attendee.Parameters.ContainsKey("SCHEDULE-STATUS"))
                        {
                            var scheduleStatus = attendee.Parameters.Get("SCHEDULE-STATUS");
                            if (scheduleStatus == "1.1" || scheduleStatus == "1.2")
                                invitationSent = true;
                        }
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(attendee.CommonName))
                            targetRecipient = target.Recipients.Add(attendee.CommonName);
                    }

                    if (targetRecipient != null)
                    {
                        recipientsToDispose.Add(targetRecipient);
                        targetRecipientsWhichShouldRemain.Add(targetRecipient);
                        targetRecipient.Type = (int) MapAttendeeType2To1(attendee.Role);
                        if (attendee.Type == "RESOURCE" || attendee.Type == "ROOM")
                            targetRecipient.Type = (int) OlMeetingRecipientType.olResource;
                        targetRecipient.Resolve();
                    }
                }

                if (source.Organizer != null && source.Organizer.Value != null)
                {
                    string sourceOrganizerEmail = string.Empty;

                    try
                    {
                        sourceOrganizerEmail = source.Organizer.Value.ToString().Substring(s_mailtoSchemaLength);
                    }
                    catch (UriFormatException ex)
                    {
                        s_logger.Warn("Ignoring invalid Uri in organizer email.", ex);
                        logger.LogWarning("Ignoring invalid Uri in organizer email.", ex);
                    }

                    if (StringComparer.InvariantCultureIgnoreCase.Compare(sourceOrganizerEmail, _outlookEmailAddress) != 0)
                    {
                        Recipient targetRecipient = null;

                        target.MeetingStatus = OlMeetingStatus.olMeetingReceived;

                        if (!string.IsNullOrEmpty(sourceOrganizerEmail) && !string.IsNullOrEmpty(source.Organizer.CommonName) && source.Organizer.CommonName != sourceOrganizerEmail)
                        {
                            try
                            {
                                targetRecipient = target.Recipients.Add(new MailAddress(sourceOrganizerEmail, source.Organizer.CommonName).ToString());
                            }
                            catch (SystemException ex) when (ex is ArgumentException || ex is FormatException)
                            {
                                s_logger.Warn("Ignoring invalid Uri in organizer email.", ex);
                                logger.LogWarning("Ignoring invalid Uri in organizer email.", ex);
                                targetRecipient = target.Recipients.Add(source.Organizer.CommonName);
                            }
                        }
                        else if (!string.IsNullOrEmpty(sourceOrganizerEmail))
                        {
                            targetRecipient = target.Recipients.Add(sourceOrganizerEmail);
                        }
                        else if (!string.IsNullOrEmpty(source.Organizer.CommonName))
                        {
                            targetRecipient = target.Recipients.Add(source.Organizer.CommonName);
                        }

                        if (targetRecipient != null)
                        {
                            recipientsToDispose.Add(targetRecipient);
                            targetRecipientsWhichShouldRemain.Add(targetRecipient);
                            targetRecipient.Type = (int) OlMeetingRecipientType.olOrganizer;

                            using (var oPa = GenericComObjectWrapper.Create(target.PropertyAccessor))
                            {
                                string organizerID = null;

                                if (targetRecipient.Resolve())
                                {
                                    using (var organizerAddressEntry = GenericComObjectWrapper.Create(targetRecipient.AddressEntry))
                                    {
                                        organizerID = organizerAddressEntry.Inner != null ? organizerAddressEntry.Inner.ID : null;
                                    }
                                }

                                if (organizerID != null && oPa.Inner != null)
                                {
                                    var propertyTagsSentRepresenting = new object[] {PR_SENT_REPRESENTING_NAME, PR_SENT_REPRESENTING_EMAIL_ADDRESS, PR_SENT_REPRESENTING_ADDRTYPE, PR_SENT_REPRESENTING_ENTRYID};
                                    var propertyTagsSender = new object[] {PR_SENDER_NAME, PR_SENDER_EMAIL_ADDRESS, PR_SENT_REPRESENTING_ADDRTYPE, PR_SENDER_ENTRYID};
                                    object[] propertyValues;

                                    propertyValues = new object[] {targetRecipient.Name, sourceOrganizerEmail, "SMTP", oPa.Inner.StringToBinary(organizerID)};

                                    try
                                    {
                                        oPa.Inner.SetProperties(propertyTagsSentRepresenting, propertyValues);

                                        if (_outlookMajorVersion >= 15)
                                        {
                                            oPa.Inner.SetProperties(propertyTagsSender, propertyValues);
                                        }
                                    }
                                    catch (COMException ex)
                                    {
                                        s_logger.Warn("Could not set property PR_SENDER_* for organizer", ex);
                                        logger.LogWarning("Could not set property PR_SENDER_* for organizer", ex);
                                    }
                                }
                            }
                        }
                    }
                    else if (target.Recipients.Count > 0)
                    {
                        target.MeetingStatus = OlMeetingStatus.olMeeting;

                        if (source.Organizer.Parameters.ContainsKey("SCHEDULE-STATUS"))
                        {
                            var scheduleStatus = source.Organizer.Parameters.Get("SCHEDULE-STATUS");
                            if (scheduleStatus == "1.1" || scheduleStatus == "1.2")
                            {
                                invitationSent = true;
                            }
                            else
                            {
                                invitationSent = false;
                            }
                        }

                        if (invitationSent)
                        {
                            using (var oPa = GenericComObjectWrapper.Create(target.PropertyAccessor))
                            {
                                if (oPa.Inner != null)
                                {
                                    try
                                    {
                                        oPa.Inner.SetProperty(PR_FINVITED, true);
                                    }
                                    catch (COMException ex)
                                    {
                                        s_logger.Warn("Could not set property PR_FINVITED for appointment", ex);
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        target.MeetingStatus = OlMeetingStatus.olNonMeeting;
                    }
                }
                else
                {
                    target.MeetingStatus = OlMeetingStatus.olNonMeeting;
                }

                for (int i = target.Recipients.Count; i > 0; i--)
                {
                    var recipient = target.Recipients[i];
                    recipientsToDispose.Add(recipient);
                    if (!IsOwnIdentity(recipient, logger))
                    {
                        if (!targetRecipientsWhichShouldRemain.Contains(recipient))
                            target.Recipients.Remove(i);
                    }
                }
            }
            finally
            {
                recipientsToDispose.ToSafeEnumerable().ToArray();
            }
        }

        private Dictionary<string, Recipient> GetOutlookRecipientsByEmailAddressesOrName(AppointmentItem appointment, HashSet<Recipient> disposeList, IEntitySynchronizationLogger logger)
        {
            Dictionary<string, Recipient> indexByEmailAddresses = new Dictionary<string, Recipient>(StringComparer.InvariantCultureIgnoreCase);

            foreach (Recipient recipient in appointment.Recipients)
            {
                disposeList.Add(recipient);
                if (!string.IsNullOrEmpty(recipient.Address))
                {
                    using (var entryWrapper = GenericComObjectWrapper.Create(recipient.AddressEntry))
                    {
                        indexByEmailAddresses[GetMailUrlOrNull(entryWrapper.Inner, recipient.Address, logger) ?? recipient.Name] = recipient;
                    }
                }
                else
                {
                    indexByEmailAddresses[recipient.Name] = recipient;
                }
            }

            return indexByEmailAddresses;
        }
    }
}
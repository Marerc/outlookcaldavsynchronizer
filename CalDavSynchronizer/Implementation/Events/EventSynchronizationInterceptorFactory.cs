using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using CalDavSynchronizer.DataAccess;
using CalDavSynchronizer.Implementation.ComWrappers;
using DDay.iCal;
using GenSync.Synchronization;
using GenSync.Synchronization.StateFactories;
using GenSync.Synchronization.States;

namespace CalDavSynchronizer.Implementation.Events
{
    class EventSynchronizationInterceptorFactory
        : ISynchronizationInterceptorFactory<AppointmentId, DateTime, IAppointmentItemWrapper, WebResourceName, string, IICalendar, IEventSynchronizationContext>

    {
        private readonly ManagedEventAttachments.AttachmentLinkStore _attachmentLinks;
        private readonly SynchronizationMode _mode;

        public EventSynchronizationInterceptorFactory(ManagedEventAttachments.AttachmentLinkStore attachmentLinks = null, SynchronizationMode mode = SynchronizationMode.MergeInBothDirections)
        {
            _attachmentLinks = attachmentLinks;
            _mode = mode;
        }

        public ISynchronizationInterceptor<AppointmentId, DateTime, IAppointmentItemWrapper, WebResourceName, string, IICalendar, IEventSynchronizationContext> Create()
        {
            if (_attachmentLinks != null) _attachmentLinks.BeginRun();
            return new EventSynchronizationInterceptor(_attachmentLinks, _mode);
        }
    }
}
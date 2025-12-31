using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class SPExternalListSubscription
{
	internal static readonly string ForwarderType = "List";

	internal static Subscription Subscribe(SPList externalList, Guid subscribingItemId, SPExternalListSubscriberType itemType, SPEventReceiverType eventType)
	{
		if (externalList == null)
		{
			ULS.SendTraceTag(1454477u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "externalList is null");
			throw new ArgumentNullException("externalList");
		}
		if (!externalList.HasExternalDataSource)
		{
			ULS.SendTraceTag(1454478u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "This is applicable only for External Lists");
			throw new ArgumentException("List is not an external list", "externalList");
		}
		using (new SPMonitoredScope("ExternalList Subscribe"))
		{
			SPListDataSource dataSource = externalList.DataSource;
			NotificationCallback notificationCallback = CreateCallback(externalList, subscribingItemId, itemType);
			EntityEventType entityEventType = GetEntityEventType(eventType);
			IEntity entity = dataSource.Entity;
			EntityExtension entityExtension = new EntityExtension(entity);
			return entityExtension.Subscribe(entityEventType, notificationCallback, dataSource.LobSystemInstance);
		}
	}

	internal static void Unsubscribe(SPList externalList, Guid subscribingItemId, SPExternalListSubscriberType itemType)
	{
		if (externalList == null)
		{
			ULS.SendTraceTag(1454479u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "externalList is null");
			throw new ArgumentNullException("externalList");
		}
		if (!externalList.HasExternalDataSource)
		{
			ULS.SendTraceTag(1454480u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "This is applicable only for External Lists");
			throw new ArgumentException("List is not an external list", "externalList");
		}
		using (new SPMonitoredScope("ExternalList Unsubscribe"))
		{
			SPListDataSource dataSource = externalList.DataSource;
			ExternalSubscriptionStoreItem subscription = GetSubscription(externalList, subscribingItemId, itemType);
			if (subscription == null)
			{
				ULS.SendTraceTag(832970u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "No subscription found for list={0} SubscribingItemId={1} SubscribingItemType={2}", new object[3] { externalList.ID, subscribingItemId, itemType }));
			}
			else
			{
				SubscriptionExtended businessSubscription = SubscriptionExtended.GetBusinessSubscription(subscription);
				IEntity entity = externalList.DataSource.Entity;
				EntityExtension entityExtension = new EntityExtension(entity);
				entityExtension.Unsubscribe(businessSubscription.GetSubscription(), dataSource.LobSystemInstance);
			}
		}
	}

	internal static ExternalSubscriptionStoreItem GetSubscription(SPList externalList, Guid subscribingItemId, SPExternalListSubscriberType itemType)
	{
		if (externalList == null)
		{
			ULS.SendTraceTag(1454481u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "externalList is null");
			throw new ArgumentNullException("externalList");
		}
		if (!externalList.HasExternalDataSource)
		{
			ULS.SendTraceTag(1454482u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "This is applicable only for External Lists");
			throw new ArgumentException("This is applicable only for External Lists", "externalList");
		}
		using (new SPMonitoredScope("ExternalList GetSubscription"))
		{
			NotificationCallback callback = CreateCallback(externalList, subscribingItemId, itemType);
			return GetSubscription(externalList.ParentWeb, callback);
		}
	}

	internal static NotificationCallback CreateCallback(SPList externalList, Guid subscribingItemId, SPExternalListSubscriberType itemType)
	{
		if (externalList == null)
		{
			ULS.SendTraceTag(1454483u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "externalList is null");
			throw new ArgumentNullException("externalList");
		}
		if (!externalList.HasExternalDataSource)
		{
			ULS.SendTraceTag(1454484u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "This is applicable only for External Lists");
			throw new ArgumentException("This is applicable only for External Lists", "externalList");
		}
		SPWeb parentWeb = externalList.ParentWeb;
		Uri uri = new Uri(parentWeb.Url + "?" + GetHash(externalList.ID, subscribingItemId, itemType));
		NotificationCallback notificationCallback = new NotificationCallback(uri.ToString());
		SPExternalListNotificationContext sPExternalListNotificationContext = new SPExternalListNotificationContext(externalList, subscribingItemId, itemType);
		notificationCallback.NotificationContext = sPExternalListNotificationContext.GetEncodedMetadata();
		notificationCallback.NotificationForwarderType = ForwarderType;
		return notificationCallback;
	}

	internal static bool IsExternalEventsEnabled(SPList externalList)
	{
		if (externalList == null)
		{
			ULS.SendTraceTag(1454485u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "externalList is null");
			throw new ArgumentNullException("externalList");
		}
		if (externalList == null || !externalList.HasExternalDataSource)
		{
			ULS.SendTraceTag(1454486u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, "This API is only for External Lists");
			throw new ArgumentException("This API is only for External Lists", "externalList");
		}
		return externalList.DataSource.SupportEvents && externalList.ParentWeb.ExternalSubscriptions.IsExternalSubscriptionFeatureEnabled();
	}

	internal static SPEventReceiverType GetEventReceiverType(SPEventType alertEventType)
	{
		SPEventReceiverType result = SPEventReceiverType.InvalidReceiver;
		switch (alertEventType)
		{
		case SPEventType.Add:
			result = SPEventReceiverType.ItemAdded;
			break;
		case SPEventType.Modify:
			result = SPEventReceiverType.ItemUpdated;
			break;
		case SPEventType.Delete:
			result = SPEventReceiverType.ItemDeleted;
			break;
		}
		return result;
	}

	internal static SPEventReceiverType GetEventReceiverType(EntityEventType entityEventType)
	{
		SPEventReceiverType result = SPEventReceiverType.InvalidReceiver;
		switch (entityEventType)
		{
		case EntityEventType.ItemAdded:
			result = SPEventReceiverType.ItemAdded;
			break;
		case EntityEventType.ItemUpdated:
			result = SPEventReceiverType.ItemUpdated;
			break;
		case EntityEventType.ItemDeleted:
			result = SPEventReceiverType.ItemDeleted;
			break;
		}
		return result;
	}

	internal static SPEventReceiverType GetEntityEventReceiverType(EntityEventType entityEventType)
	{
		SPEventReceiverType result = SPEventReceiverType.InvalidReceiver;
		switch (entityEventType)
		{
		case EntityEventType.ItemAdded:
			result = SPEventReceiverType.EntityInstanceAdded;
			break;
		case EntityEventType.ItemUpdated:
			result = SPEventReceiverType.EntityInstanceUpdated;
			break;
		case EntityEventType.ItemDeleted:
			result = SPEventReceiverType.EntityInstanceDeleted;
			break;
		}
		return result;
	}

	internal static EntityEventType GetEntityEventType(SPEventReceiverType eventReceiverType)
	{
		return eventReceiverType switch
		{
			SPEventReceiverType.ItemAdded => EntityEventType.ItemAdded, 
			SPEventReceiverType.ItemUpdated => EntityEventType.ItemUpdated, 
			SPEventReceiverType.ItemDeleted => EntityEventType.ItemDeleted, 
			_ => throw new ArgumentException(SPResource.GetString("ExternalListAlertsNotSupportedEventType")), 
		};
	}

	internal static bool IsEventTypeSupported(SPEventReceiverType eventType)
	{
		if (eventType != SPEventReceiverType.ItemAdded && eventType != SPEventReceiverType.ItemUpdated)
		{
			return eventType == SPEventReceiverType.ItemDeleted;
		}
		return true;
	}

	private static string GetHash(Guid externalListId, Guid subscribingItemId, SPExternalListSubscriberType itemType)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(externalListId);
		stringBuilder.Append(subscribingItemId.ToString());
		stringBuilder.Append(itemType.ToString());
		using MemoryStream stream = new MemoryStream(Encoding.UTF8.GetBytes(stringBuilder.ToString()), writable: false);
		return SPUtility.ComputeStreamHash(stream);
	}

	private static ExternalSubscriptionStoreItem GetSubscription(SPWeb web, NotificationCallback callback)
	{
		ExternalSubscriptionStoreItem[] matchingSubscriptions = null;
		SPSecurity.RunWithElevatedSiteAndWeb(web, delegate(SPSite elevatedSite, SPWeb elevatedWeb)
		{
			matchingSubscriptions = elevatedWeb.ExternalSubscriptions.GetSubscriptionsByCallback(callback);
		});
		if (matchingSubscriptions == null || matchingSubscriptions.Length != 1)
		{
			string text = "Number of subscription for the given callback information is not exactly one. Actual Count = " + ((matchingSubscriptions != null) ? matchingSubscriptions.Length : 0);
			ULS.SendTraceTag(1454487u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.High, text);
			throw new InvalidOperationException(text);
		}
		return matchingSubscriptions[0];
	}
}

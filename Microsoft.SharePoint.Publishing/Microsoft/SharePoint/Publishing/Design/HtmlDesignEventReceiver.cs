using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Design;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class HtmlDesignEventReceiver : SPItemEventReceiver
{
	private const string StrHtmlDesignEventReceiverName = "Html Design";

	private static Hashtable eventslocks;

	internal static Hashtable EventsLocks
	{
		get
		{
			if (eventslocks == null)
			{
				eventslocks = new Hashtable();
			}
			return eventslocks;
		}
	}

	private static SPEventReceiverDefinitionCollection GetMasterPageEventHandlers(SPWeb rootWeb)
	{
		SPDocumentLibrary sPDocumentLibrary = rootWeb.GetCatalog(SPListTemplateType.MasterPageCatalog) as SPDocumentLibrary;
		if (sPDocumentLibrary == null)
		{
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		return sPDocumentLibrary.EventReceivers;
	}

	internal static void Register(SPWeb rootWeb)
	{
		SPEventReceiverDefinitionCollection masterPageEventHandlers = GetMasterPageEventHandlers(rootWeb);
		Type typeFromHandle = typeof(HtmlDesignEventReceiver);
		string fullName = typeFromHandle.Assembly.FullName;
		string fullName2 = typeFromHandle.FullName;
		CommonUtilities.AddEventHandler(masterPageEventHandlers, "Html Design", fullName, fullName2, SPEventReceiverType.ItemAdded, 100, SPEventReceiverSynchronization.Synchronous);
		CommonUtilities.AddEventHandler(masterPageEventHandlers, "Html Design", fullName, fullName2, SPEventReceiverType.ItemUpdated, 101, SPEventReceiverSynchronization.Synchronous);
		CommonUtilities.AddEventHandler(masterPageEventHandlers, "Html Design", fullName, fullName2, SPEventReceiverType.ItemUpdating, 102, SPEventReceiverSynchronization.Synchronous);
		CommonUtilities.AddEventHandler(masterPageEventHandlers, "Html Design", fullName, fullName2, SPEventReceiverType.ItemDeleting, 103, SPEventReceiverSynchronization.Synchronous);
		CommonUtilities.AddEventHandler(masterPageEventHandlers, "Html Design", fullName, fullName2, SPEventReceiverType.ItemCheckedIn, 105, SPEventReceiverSynchronization.Synchronous);
		CommonUtilities.AddEventHandler(masterPageEventHandlers, "Html Design", fullName, fullName2, SPEventReceiverType.ItemCheckingOut, 106, SPEventReceiverSynchronization.Synchronous);
		CommonUtilities.AddEventHandler(masterPageEventHandlers, "Html Design", fullName, fullName2, SPEventReceiverType.ItemUncheckingOut, 107, SPEventReceiverSynchronization.Synchronous);
		CommonUtilities.AddEventHandler(masterPageEventHandlers, "Html Design", fullName, fullName2, SPEventReceiverType.ItemFileMoving, 108, SPEventReceiverSynchronization.Synchronous);
		CommonUtilities.AddEventHandler(masterPageEventHandlers, "Html Design", fullName, fullName2, SPEventReceiverType.ItemAdding, 109, SPEventReceiverSynchronization.Synchronous);
	}

	internal static void UnRegister(SPWeb rootWeb)
	{
		SPEventReceiverDefinitionCollection masterPageEventHandlers = GetMasterPageEventHandlers(rootWeb);
		CommonUtilities.RemoveEventHandler(masterPageEventHandlers, "Html Design", SPEventReceiverType.ItemAdded);
		CommonUtilities.RemoveEventHandler(masterPageEventHandlers, "Html Design", SPEventReceiverType.ItemUpdated);
		CommonUtilities.RemoveEventHandler(masterPageEventHandlers, "Html Design", SPEventReceiverType.ItemUpdating);
		CommonUtilities.RemoveEventHandler(masterPageEventHandlers, "Html Design", SPEventReceiverType.ItemDeleting);
		CommonUtilities.RemoveEventHandler(masterPageEventHandlers, "Html Design", SPEventReceiverType.ItemCheckedIn);
		CommonUtilities.RemoveEventHandler(masterPageEventHandlers, "Html Design", SPEventReceiverType.ItemCheckingOut);
		CommonUtilities.RemoveEventHandler(masterPageEventHandlers, "Html Design", SPEventReceiverType.ItemUncheckingOut);
		CommonUtilities.RemoveEventHandler(masterPageEventHandlers, "Html Design", SPEventReceiverType.ItemFileMoving);
		CommonUtilities.RemoveEventHandler(masterPageEventHandlers, "Html Design", SPEventReceiverType.ItemAdding);
	}

	internal static bool ShouldProcessCurrentEventAndAcquireLock(string key)
	{
		key = key.ToUpperInvariant();
		lock (EventsLocks)
		{
			object obj = EventsLocks[key];
			if (obj == null)
			{
				EventsLocks[key] = true;
				return true;
			}
		}
		return false;
	}

	internal static void ReleaseDesignHtmlEventLock(string key)
	{
		key = key.ToUpperInvariant();
		lock (EventsLocks)
		{
			EventsLocks[key] = null;
		}
	}

	internal static void RunOnlyIfFirstEvent(SPItemEventProperties properties, Action<SPItemEventProperties, FileWithStatus> action)
	{
		string eventKey = DesignUtilities.GetEventKey(properties);
		if (string.IsNullOrEmpty(eventKey))
		{
			ULS.SendTraceTag(894795u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "HtmlDesign: Could not determine key, skipping");
			return;
		}
		bool flag = ShouldProcessCurrentEventAndAcquireLock(eventKey);
		ULS.SendTraceTag(659584u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "HtmlDesign:[{3}:{1}] for key[{0}] EventAfterUrl:{2}", eventKey, properties.EventType.ToString(), properties.AfterUrl, flag ? "RUNNING" : "SKIPPING");
		if (!flag)
		{
			return;
		}
		try
		{
			if ((properties.AfterUrl == null || !properties.AfterUrl.EndsWith("__DeviceChannelMappings.aspx", StringComparison.OrdinalIgnoreCase)) && properties.ListItem != null)
			{
				FileWithStatus fileWithStatus = DesignUtilities.GetFileWithStatus(properties.Web, properties.ListItem);
				action(properties, fileWithStatus);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2451424u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "HtmlDesign:[Unexpected exception:{1}] for key[{0}] EventAfterUrl:{2} with exception message: {3}", eventKey, properties.EventType.ToString(), properties.AfterUrl, ex);
		}
		finally
		{
			ULS.SendTraceTag(659585u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "HtmlDesign:[FINISHED:{1}] for key[{0}] EventAfterUrl:{2}", eventKey, properties.EventType.ToString(), properties.AfterUrl);
			ReleaseDesignHtmlEventLock(eventKey);
		}
	}

	public override void ItemAdding(SPItemEventProperties eventProperties)
	{
		using (new SPMonitoredScope("HtmlDesign: Item Adding", 1000u))
		{
			RunOnlyIfFirstEvent(eventProperties, delegate(SPItemEventProperties properties, FileWithStatus fileWithStatus)
			{
				fileWithStatus.OnItemAdding(properties);
			});
		}
	}

	public override void ItemAdded(SPItemEventProperties eventProperties)
	{
		using (new SPMonitoredScope("HtmlDesign: Item Added", 1000u))
		{
			RunOnlyIfFirstEvent(eventProperties, delegate(SPItemEventProperties properties, FileWithStatus fileWithStatus)
			{
				fileWithStatus.OnItemAdded(properties);
			});
		}
	}

	public override void ItemUpdating(SPItemEventProperties eventProperties)
	{
		using (new SPMonitoredScope("HtmlDesign: Item Updating", 1000u))
		{
			RunOnlyIfFirstEvent(eventProperties, delegate(SPItemEventProperties properties, FileWithStatus fileWithStatus)
			{
				fileWithStatus.OnItemUpdating(properties);
			});
		}
	}

	public override void ItemDeleting(SPItemEventProperties eventProperties)
	{
		using (new SPMonitoredScope("HtmlDesign: Item Deleting", 500u))
		{
			RunOnlyIfFirstEvent(eventProperties, delegate(SPItemEventProperties properties, FileWithStatus fileWithStatus)
			{
				fileWithStatus.OnItemDeleting(properties);
			});
		}
	}

	public override void ItemCheckedIn(SPItemEventProperties eventProperties)
	{
		using (new SPMonitoredScope("HtmlDesign: Item Checked In", 500u))
		{
			RunOnlyIfFirstEvent(eventProperties, delegate(SPItemEventProperties properties, FileWithStatus fileWithStatus)
			{
				fileWithStatus.OnItemCheckedIn(properties);
			});
		}
	}

	public override void ItemCheckingOut(SPItemEventProperties eventProperties)
	{
		using (new SPMonitoredScope("HtmlDesign: Item Checking Out", 500u))
		{
			RunOnlyIfFirstEvent(eventProperties, delegate(SPItemEventProperties properties, FileWithStatus fileWithStatus)
			{
				fileWithStatus.OnItemCheckingOut(properties);
			});
		}
	}

	public override void ItemUncheckingOut(SPItemEventProperties eventProperties)
	{
		using (new SPMonitoredScope("HtmlDesign: Item Unchecking Out", 500u))
		{
			RunOnlyIfFirstEvent(eventProperties, delegate(SPItemEventProperties properties, FileWithStatus fileWithStatus)
			{
				fileWithStatus.OnItemUncheckingOut(properties);
			});
		}
	}

	public override void ItemFileMoving(SPItemEventProperties eventProperties)
	{
		using (new SPMonitoredScope("HtmlDesign: Item File Moving", 500u))
		{
			RunOnlyIfFirstEvent(eventProperties, delegate(SPItemEventProperties properties, FileWithStatus fileWithStatus)
			{
				fileWithStatus.OnItemFileMoving(properties);
			});
		}
	}

	public override void ItemUpdated(SPItemEventProperties eventProperties)
	{
		using (new SPMonitoredScope("HtmlDesign: Item Updated", 1000u, new SPSqlQueryCounter(1)))
		{
			RunOnlyIfFirstEvent(eventProperties, delegate(SPItemEventProperties properties, FileWithStatus fileWithStatus)
			{
				fileWithStatus.OnItemUpdated(properties);
			});
		}
	}
}

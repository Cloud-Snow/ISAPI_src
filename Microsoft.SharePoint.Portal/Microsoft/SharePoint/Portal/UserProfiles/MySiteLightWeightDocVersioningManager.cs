using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class MySiteLightWeightDocVersioningManager : SPItemEventReceiver
{
	public static void RegisterEventReceivers(SPList myDocLib)
	{
		try
		{
			ULS.SendTraceTag(1680975u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Register My Site Document Library Light Weight Doc Versioning Manager List Item Event Receivers");
			if (!AreLWEventReceiversRegistered(myDocLib))
			{
				MySiteLightWeightDocVersioningItemEventReceiver.RegisterEventReceiver(myDocLib, SPEventReceiverType.ItemUpdating, SPEventReceiverSynchronization.Synchronous);
				MySiteLightWeightDocVersioningItemEventReceiver.RegisterEventReceiver(myDocLib, SPEventReceiverType.ItemUpdated, SPEventReceiverSynchronization.Asynchronous);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1680976u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteLightWeightDocVersioningManager.RegisterEventReceivers:Exception", ex.ToString());
			throw;
		}
	}

	public static void UnregisterEventReceivers(SPList myDocLib)
	{
		try
		{
			ULS.SendTraceTag(1680977u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Unregister My Site Document Library Light Weight Doc Versioning Manager List Item Event Receivers");
			List<SPEventReceiverDefinition> list = new List<SPEventReceiverDefinition>();
			foreach (SPEventReceiverDefinition eventReceiver in myDocLib.EventReceivers)
			{
				if (eventReceiver.Class == typeof(MySiteLightWeightDocVersioningItemEventReceiver).FullName)
				{
					list.Add(eventReceiver);
				}
			}
			foreach (SPEventReceiverDefinition item in list)
			{
				item.Delete();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1680978u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteLightWeightDocVersioningManager.UnregisterEventReceivers:Exception", ex.ToString());
			throw;
		}
	}

	public static bool AreLWEventReceiversRegistered(SPList myDocLib)
	{
		return MySiteDocumentLibraryItemEventReceiver.AreEventReceiversRegistered(myDocLib, typeof(MySiteLightWeightDocVersioningItemEventReceiver), 2);
	}
}

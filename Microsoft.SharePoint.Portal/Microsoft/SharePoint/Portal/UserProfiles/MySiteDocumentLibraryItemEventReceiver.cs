using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class MySiteDocumentLibraryItemEventReceiver : SPItemEventReceiver
{
	private static Guid IsMyDocumentsFieldGuid = new Guid("8100A343-029A-470A-AE87-27E8D038D781");

	public static bool AreEventReceiversRegistered(SPList list, Type type, int count)
	{
		int num = 0;
		foreach (SPEventReceiverDefinition eventReceiver in list.EventReceivers)
		{
			if (eventReceiver.Class == type.FullName)
			{
				num = checked(num + 1);
				if (num == count)
				{
					return true;
				}
			}
		}
		return false;
	}

	public static bool AreSharingHintEventReceiversRegistered(SPList myDocLib)
	{
		return AreEventReceiversRegistered(myDocLib, typeof(MySiteDocumentLibraryItemEventReceiver), 1);
	}

	public static void RegisterEventReceivers(SPList myDocLib)
	{
		try
		{
			ULS.SendTraceTag(1680923u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Register My Site Document Library Feature List Item Event Receivers");
			if (!AreSharingHintEventReceiversRegistered(myDocLib))
			{
				RegisterEventReceiver(myDocLib, SPEventReceiverType.ItemAdding, SPEventReceiverSynchronization.Synchronous);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1680924u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryItemEventReceiver.RegisterEventReceivers:Exception", ex.ToString());
			throw;
		}
	}

	public static void RegisterEventReceiver(SPList myDocLib, SPEventReceiverType eventReceiverType, SPEventReceiverSynchronization eventReceiverSynchronization)
	{
		SPEventReceiverDefinition sPEventReceiverDefinition = myDocLib.EventReceivers.Add();
		Type typeFromHandle = typeof(MySiteDocumentLibraryItemEventReceiver);
		sPEventReceiverDefinition.Type = eventReceiverType;
		sPEventReceiverDefinition.Assembly = typeFromHandle.Assembly.FullName;
		sPEventReceiverDefinition.Class = typeFromHandle.FullName;
		sPEventReceiverDefinition.Synchronization = eventReceiverSynchronization;
		sPEventReceiverDefinition.Update();
	}

	public static void UnregisterEventReceivers(SPList myDocLib)
	{
		try
		{
			ULS.SendTraceTag(1680925u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Unregister My Site Document Library Feature List Item Event Receivers");
			List<SPEventReceiverDefinition> list = new List<SPEventReceiverDefinition>();
			foreach (SPEventReceiverDefinition eventReceiver in myDocLib.EventReceivers)
			{
				if (eventReceiver.Class == typeof(MySiteDocumentLibraryItemEventReceiver).FullName)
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
			ULS.SendTraceTag(1680926u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryItemEventReceiver.UnregisterEventReceivers:Exception", ex.ToString());
			throw;
		}
	}

	public override void ItemAdding(SPItemEventProperties properties)
	{
		try
		{
			InitializeIsMyDocumentsField(properties);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1680927u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryItemEventReceiver.ItemAdding:Exception", ex.ToString());
			throw;
		}
	}

	private static void InitializeIsMyDocumentsField(SPItemEventProperties properties)
	{
		properties.AfterProperties["IsMyDocuments"] = 1;
	}
}

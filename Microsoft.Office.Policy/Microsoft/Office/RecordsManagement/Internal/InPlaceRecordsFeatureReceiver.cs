using System;
using System.Security.Permissions;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.RecordsManagement.RecordsRepository;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class InPlaceRecordsFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties != null && properties.Feature != null && properties.Feature.Parent != null)
		{
			SPSite sPSite = (SPSite)properties.Feature.Parent;
			if (Records.GetRecordDefinitionForSite(sPSite) == RecordRestrictions.None)
			{
				Records.SetRecordDefinitionForSite(sPSite, sPSite.RootWeb.WebTemplate.Equals("OFFILE", StringComparison.OrdinalIgnoreCase) ? RecordRestrictions.BlockDelete : (RecordRestrictions.BlockDelete | RecordRestrictions.BlockEdit));
			}
			CommonUtility.AddEventHandler(sPSite.EventReceivers, ListTemplateProvisioningEventReceiver.ReceiverName, typeof(ListTemplateProvisioningEventReceiver), SPEventReceiverType.ListAdded, 1000);
			CommonUtility.AddEventHandler(sPSite.EventReceivers, "ECM_HoldRecordPropertyPurgeEventReceiver", typeof(HoldRecordSiteEventReceiver), SPEventReceiverType.ItemAdding, 1000);
			ULS.SendTraceTag(1698195248u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "List event receiver for records library(ListAdded) & Purge Records and Holds Properties (ItemAdding) event handlers added to SPSite : {0}", sPSite.Url);
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		if (properties != null && properties.Feature != null && properties.Feature.Parent != null)
		{
			SPSite sPSite = (SPSite)properties.Feature.Parent;
			CommonUtility.RemoveEventHandler(sPSite.EventReceivers, ListTemplateProvisioningEventReceiver.ReceiverName, SPEventReceiverType.ListAdded);
		}
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}
}

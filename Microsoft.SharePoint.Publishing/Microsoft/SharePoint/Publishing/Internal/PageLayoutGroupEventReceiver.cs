using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Publishing.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal class PageLayoutGroupEventReceiver : SPItemEventReceiver
{
	private const string PageLayoutGroupEventReceiverName = "PageLayoutGroupEventReceiverName";

	internal static void Unregister(SPList masterPageGallery)
	{
		CommonUtilities.ConfirmNotNull(masterPageGallery, "masterPageGallery");
		ULS.SendTraceTag(104085u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "{0}", "Start PageLayoutGroupEventReceiver.Unregister()");
		SPEventReceiverDefinitionCollection eventReceivers = masterPageGallery.EventReceivers;
		CommonUtilities.RemoveEventHandler(eventReceivers, "PageLayoutGroupEventReceiverName", SPEventReceiverType.ItemUpdating);
		CommonUtilities.RemoveEventHandler(eventReceivers, "PageLayoutGroupEventReceiverName", SPEventReceiverType.ItemDeleting);
		CommonUtilities.RemoveEventHandler(eventReceivers, "PageLayoutGroupEventReceiverName", SPEventReceiverType.ItemFileMoving);
		ULS.SendTraceTag(104086u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "{0}", "End PageLayoutGroupEventReceiver.Unregister()");
	}

	public override void ItemUpdating(SPItemEventProperties properties)
	{
	}

	public override void ItemFileMoving(SPItemEventProperties properties)
	{
	}

	public override void ItemDeleting(SPItemEventProperties properties)
	{
	}
}

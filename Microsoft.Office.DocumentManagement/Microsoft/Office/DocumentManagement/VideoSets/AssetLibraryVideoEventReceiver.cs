using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;

namespace Microsoft.Office.DocumentManagement.VideoSets;

internal class AssetLibraryVideoEventReceiver : SPListEventReceiver
{
	internal static readonly string ReceiverName = typeof(AssetLibraryVideoEventReceiver).Name;

	internal static readonly int SequenceNumber = 2500;

	public override void ListAdded(SPListEventProperties properties)
	{
		ULS.SendTraceTag(106561u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "AssetLibraryVideo EventReceiver: start.");
		CommonUtilities.ConfirmNotNull(properties, "properties");
		base.ListAdded(properties);
		if (851 == properties.TemplateId)
		{
			ULS.SendTraceTag(317602u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "AssetLibraryVideo EventReceiver: try to remove the video rendition from the new item drop down.");
			using (SPWeb sPWeb = properties.Web)
			{
				SPWeb sPWeb2 = sPWeb;
				SPList sPList = null;
				SPSite sPSite = null;
				SPWeb sPWeb3 = null;
				try
				{
					sPList = properties.List;
				}
				catch (ArgumentException)
				{
					sPList = null;
				}
				try
				{
					if (sPList == null)
					{
						sPSite = new SPSite(properties.SiteId);
						sPWeb3 = sPSite.OpenWeb(properties.WebId);
						sPList = sPWeb3.Lists[properties.ListId];
						sPWeb2 = sPWeb3;
					}
					if (sPList != null)
					{
						VideoSetUtility.RemoveVideoRenditionFromNewItemDropDown(sPList);
					}
					if (sPWeb2 != null)
					{
						VideoSetUtility.EnsureCustomUploadPage(sPWeb2);
					}
				}
				finally
				{
					sPWeb3?.Close();
					sPSite?.Close();
				}
			}
			ULS.SendTraceTag(317603u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "AssetLibraryVideo EventReceiver: successfully removed the video rendition from the new item drop down.");
		}
		else
		{
			ULS.SendTraceTag(106563u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "AssetLibraryVideo EventReceiver: the current list is not asset library.");
		}
		ULS.SendTraceTag(106562u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "AssetLibraryVideo EventReceiver: end.");
	}
}

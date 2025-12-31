using System;
using Microsoft.Office.DocumentManagement.VideoSets;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;

namespace Microsoft.Office.DocumentManagement.DocumentSets;

internal class DocumentSetEventReceiver : SPItemEventReceiver
{
	public override void ItemUpdated(SPItemEventProperties properties)
	{
		MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("DocumentSetEventReceiver.ItemUpdated");
		monitoredScopeWrapper.RunWithMonitoredScope(delegate
		{
			if (properties.ListItem.ProgId.Equals("Sharepoint.VideoSet", StringComparison.OrdinalIgnoreCase) && PagesListCPVEventReceiver.IsApproveOrScheduled(properties))
			{
				ApproveVideosetContents(properties);
			}
			SPFolder folder = properties.ListItem.Folder;
			DocumentSet documentSet = DocumentSet.GetDocumentSet(folder, properties.ListItem);
			documentSet.SyncMetadata();
		});
	}

	private static void ApproveVideosetContents(SPItemEventProperties properties)
	{
		SPList list = properties.List;
		if (!list.EnableModeration)
		{
			return;
		}
		VideoSet videoSet = VideoSet.GetVideoSet(properties.ListItem.Folder);
		foreach (SPFolder subFolder in videoSet.Folder.SubFolders)
		{
			CommonUtility.ApproveFolderIfListRequires(list, subFolder);
		}
		foreach (SPFile file3 in videoSet.Folder.Files)
		{
			CommonUtility.ApproveFileIfListRequires(list, file3);
		}
		SPFolder sPFolder = videoSet.Folder.SubFolders["Preview Images"];
		foreach (SPFile file4 in sPFolder.Files)
		{
			CommonUtility.ApproveFileIfListRequires(list, file4);
		}
	}
}

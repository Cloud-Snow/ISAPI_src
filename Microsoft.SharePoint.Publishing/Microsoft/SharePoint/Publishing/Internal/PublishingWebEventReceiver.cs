using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Deployment;

namespace Microsoft.SharePoint.Publishing.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class PublishingWebEventReceiver : SPItemEventReceiver
{
	public override void ItemFileMoving(SPItemEventProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		ULS.SendTraceTag(913275494u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "PublishingWebEventReceiver:ItemFileMoving: item {0}", properties.BeforeUrl);
		using SPWeb sPWeb = properties.OpenWeb();
		SPListItem listItem = properties.ListItem;
		SPList sPList = listItem?.ParentList;
		if (sPList != null && sPList is SPDocumentLibrary && listItem != null && listItem.FileSystemObjectType == SPFileSystemObjectType.File)
		{
			SPFile file = sPWeb.GetFile(properties.BeforeUrl);
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(sPWeb);
			if (publishingWeb.DefaultPage != null && publishingWeb.DefaultPage.UniqueId == file.UniqueId)
			{
				publishingWeb.DefaultPageUrl = properties.AfterUrl;
				publishingWeb.Update();
				ULS.SendTraceTag(913275495u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "PublishingWebEventReceiver:ItemFileMoving: auto-updated welcome page from '{0}' to new name '{1}'", properties.BeforeUrl, properties.AfterUrl);
			}
		}
	}

	public override void ItemDeleting(SPItemEventProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		ULS.SendTraceTag(913275496u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "PublishingWebEventReceiver:ItemDeleting: item {0}", properties.BeforeUrl);
		AbortDeleteOfDefaultPage(properties);
	}

	private static void AbortDeleteOfDefaultPage(SPItemEventProperties properties)
	{
		if (SPImportContext.Current != null && SPImportContext.Current.IsRunning)
		{
			return;
		}
		using SPWeb sPWeb = properties.OpenWeb();
		SPListItem listItem = properties.ListItem;
		SPList sPList = listItem?.ParentList;
		if (sPList == null || !(sPList is SPDocumentLibrary) || listItem == null)
		{
			return;
		}
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(sPWeb);
		if (publishingWeb.DefaultPage == null)
		{
			return;
		}
		SPFile defaultPage = publishingWeb.DefaultPage;
		if (listItem.FileSystemObjectType == SPFileSystemObjectType.Folder)
		{
			SPFolder folder = sPWeb.GetFolder(properties.BeforeUrl);
			string value = CommonUtilities.EnsureEndsWithPathSeparator(folder.ServerRelativeUrl);
			if (defaultPage.ServerRelativeUrl.StartsWith(value, StringComparison.OrdinalIgnoreCase))
			{
				ULS.SendTraceTag(1635153206u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Preventing delete of the folder {0} which contains welcome page", properties.BeforeUrl);
				properties.Status = SPEventReceiverStatus.CancelWithError;
				properties.ErrorMessage = Resources.GetString("ErrorCannotDeleteFolderContainsWelcomePage");
			}
		}
		else if (listItem.FileSystemObjectType == SPFileSystemObjectType.File)
		{
			SPFile file = sPWeb.GetFile(properties.BeforeUrl);
			if (defaultPage.UniqueId == file.UniqueId)
			{
				ULS.SendTraceTag(913799479u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Preventing delete of welcome page {0}", properties.BeforeUrl);
				properties.Status = SPEventReceiverStatus.CancelWithError;
				properties.ErrorMessage = Resources.GetString("ErrorCannotDeleteWelcomePage");
			}
		}
	}
}

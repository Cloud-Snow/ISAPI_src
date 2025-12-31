using System;
using System.IO;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingPageRouter : IPublishingPageRouter
{
	public PublishingPageRouter()
	{
	}

	bool IPublishingPageRouter.RoutePublishingPage(PublishingPage originalPage, string checkInComments, out string finalDestination)
	{
		SPListItem itemToRoute = originalPage.ListItem;
		SPWeb web = itemToRoute.Web;
		bool routeSucceeded = false;
		finalDestination = string.Empty;
		EcmDocumentRoutingWeb ecmDocumentRoutingWeb = new EcmDocumentRoutingWeb(web);
		if (ecmDocumentRoutingWeb.IsRoutingEnabled)
		{
			string finalFolderUrl = string.Empty;
			SPFolder sPFolder = itemToRoute.File.ParentFolder;
			string currentFolderUrl = sPFolder.ServerRelativeUrl;
			CommonUtilities.RunWithElevatedSiteAndWebEx(web.Site, web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
			{
				EcmDocumentRoutingWeb ecmDocumentRoutingWeb2 = new EcmDocumentRoutingWeb(webElev);
				EcmDocumentRouter router = ecmDocumentRoutingWeb2.Router;
				string finalRoutingDestinationFolderUrl = router.GetFinalRoutingDestinationFolderUrl(itemToRoute);
				if (!string.IsNullOrEmpty(finalRoutingDestinationFolderUrl))
				{
					Uri uri = new Uri(finalRoutingDestinationFolderUrl);
					finalFolderUrl = ((uri != null) ? uri.AbsolutePath : string.Empty);
					routeSucceeded = !string.IsNullOrEmpty(finalFolderUrl);
				}
				if (!routeSucceeded)
				{
					SPFolder targetFolder = webElev.GetFolder(currentFolderUrl);
					DocumentRouterAutoFolderSettings autoFolderSettings = ecmDocumentRoutingWeb2.AutoFolderSettings;
					AutoFolderHelper.GetOrCreateVolumeBasedAutoFolder(autoFolderSettings, ref targetFolder);
					finalFolderUrl = targetFolder.ServerRelativeUrl;
				}
				routeSucceeded = !string.IsNullOrEmpty(finalFolderUrl);
			});
			string url = sPFolder.Url;
			if (routeSucceeded && finalFolderUrl != sPFolder.ServerRelativeUrl)
			{
				sPFolder = web.GetFolder(finalFolderUrl);
			}
			if (url.Equals(sPFolder.Url, StringComparison.OrdinalIgnoreCase))
			{
				return false;
			}
			return SavePageToFinalLocation(ecmDocumentRoutingWeb, sPFolder, itemToRoute, checkInComments, out finalDestination);
		}
		return false;
	}

	private static bool SavePageToFinalLocation(EcmDocumentRoutingWeb edrWeb, SPFolder targetLocation, SPListItem itemToRoute, string checkInComments, out string routedDestination)
	{
		routedDestination = string.Empty;
		if (edrWeb == null || itemToRoute == null || targetLocation == null)
		{
			return false;
		}
		SPWeb contextWeb = edrWeb.ContextWeb;
		SPFile file = itemToRoute.File;
		if (itemToRoute.ParentList.EnableModeration && itemToRoute.HasPublishedVersion)
		{
			ULS.SendTraceTag(1731226673u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.High, "Page Routing: Page {0} was not routed because it was already published", itemToRoute.Url);
			return false;
		}
		string url = itemToRoute.Url;
		string fileName = Path.GetFileName(itemToRoute.Url);
		string text = SPUrlUtility.CombineUrl(targetLocation.ServerRelativeUrl, fileName);
		bool flag = false;
		try
		{
			try
			{
				file.MoveTo(text, SPMoveOperations.BypassApprovePermission, requireWebFilePermission: false);
				ULS.SendTraceTag(1731226674u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine Page Router: Successfully routed item {0} to {1}", url, text);
				flag = true;
			}
			catch (DirectoryNotFoundException)
			{
				ULS.SendTraceTag(1731226675u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.High, "Routing Engine Page Router: Routing failed because the target library could not be found.  Intended final destination: {0}", targetLocation.ServerRelativeUrl);
			}
			catch (SPException ex2)
			{
				string text2 = OfficialFileCore.MakeUniqueName(fileName, targetLocation, contextWeb, bIsDocSet: false, 1);
				text = SPUrlUtility.CombineUrl(targetLocation.ServerRelativeUrl, text2);
				file.MoveTo(text, SPMoveOperations.BypassApprovePermission, requireWebFilePermission: false);
				ULS.SendTraceTag(1731226676u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine Page Router: Successfully routed item {0} to {1} after a name conflict: {2}", url, text2, ex2.Message);
				flag = true;
			}
			if (flag)
			{
				if (file.CheckOutType != SPFile.SPCheckOutType.None)
				{
					file.CheckIn(checkInComments);
				}
				routedDestination = contextWeb.Site.MakeFullUrl(file.ServerRelativeUrl);
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(1731226677u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "Routing Engine Page Router: Routing publishing page {0} failed: {1}", url, ex3.Message);
		}
		return flag;
	}
}

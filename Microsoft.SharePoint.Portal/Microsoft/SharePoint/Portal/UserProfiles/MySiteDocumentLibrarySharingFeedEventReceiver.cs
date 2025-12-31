using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class MySiteDocumentLibrarySharingFeedEventReceiver : SPSecurityEventReceiver
{
	public static void RegisterEventReceiver(SPWeb web)
	{
		try
		{
			ULS.SendTraceTag(1680968u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Register My Site Document Library Sharing Feed Event Receiver");
			SPEventReceiverDefinition sPEventReceiverDefinition = web.EventReceivers.Add();
			Type typeFromHandle = typeof(MySiteDocumentLibrarySharingFeedEventReceiver);
			sPEventReceiverDefinition.Type = SPEventReceiverType.RoleAssignmentAdded;
			sPEventReceiverDefinition.Assembly = typeFromHandle.Assembly.FullName;
			sPEventReceiverDefinition.Class = typeFromHandle.FullName;
			sPEventReceiverDefinition.Synchronization = SPEventReceiverSynchronization.Asynchronous;
			sPEventReceiverDefinition.Update();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1680969u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibrarySharingFeedEventReceiver.RegisterEventReciver:Exception", ex.ToString());
			throw;
		}
	}

	public static void UnregisterEventReceivers(SPWeb web)
	{
		try
		{
			ULS.SendTraceTag(1680970u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "Unregister My Site Document Library Sharing Feed Event Receiver");
			List<SPEventReceiverDefinition> list = new List<SPEventReceiverDefinition>();
			foreach (SPEventReceiverDefinition eventReceiver in web.EventReceivers)
			{
				if (eventReceiver.Class == typeof(MySiteDocumentLibrarySharingFeedEventReceiver).FullName)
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
			ULS.SendTraceTag(1680971u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibrarySharingFeedEventReceiver.UnregisterEventReceivers:Exception", ex.ToString());
			throw;
		}
	}

	public override void RoleAssignmentAdded(SPSecurityEventProperties properties)
	{
		try
		{
			ULS.SendTraceTag(1115545u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "MySiteDocumentLibrarySharingFeedEventReceiver::RoleAssignmentAdded invoked for web {0}", properties.WebFullUrl);
			if (properties.ScopeUrl.Length == 0)
			{
				ULS.SendTraceTag(5574917u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "MySiteDocumentLibrarySharingFeedEventReceiver::RoleAssignmentAdded ScopeUrl is empty");
				return;
			}
			using (new SPMonitoredScope("MySiteDocumentLibrarySharingFeedEventReceiver RoleAssignmentAdded handler"))
			{
				base.RoleAssignmentAdded(properties);
				if (IssueDocumentSharingFeedUpdate(properties))
				{
					ULS.SendTraceTag(1115546u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "MySiteDocumentLibrarySharingFeedEventReceiver::RoleAssignmentAdded executed successfully");
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1680972u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Unexpected, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibrarySharingFeedEventReceiver.RoleAssignmentAdded:Exception", ex.ToString());
			throw;
		}
	}

	private static bool IssueDocumentSharingFeedUpdate(SPSecurityEventProperties properties)
	{
		SPServiceContext context = SPServiceContext.GetContext(properties.Web.Site);
		string text = properties.Web.Site.MakeFullUrl(properties.ScopeUrl);
		ULS.SendTraceTag(5574918u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, "MySiteDocumentLibrarySharingFeedEventReceiver::IssueDocumentSharingFeedUpdate invoked for URL {0}", text);
		SPListItem listItem = properties.Web.GetListItem(text);
		if (listItem == null)
		{
			ULS.SendTraceTag(5574919u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "MySiteDocumentLibrarySharingFeedEventReceiver::IssueDocumentSharingFeedUpdate item is null");
			return false;
		}
		SPMicrofeedManager sPMicrofeedManager = new SPMicrofeedManager(context, properties.SiteId, properties.Web.ID, listItem.UniqueId, UserProfileApplicationProxy.GetRawPartitionID(context));
		if (!sPMicrofeedManager.IsPublisher())
		{
			ULS.SendTraceTag(5574920u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "MySiteDocumentLibrarySharingFeedEventReceiver::IssueDocumentSharingFeedUpdate item is not followed");
			return false;
		}
		SPMicrofeedRetrievalOptions sPMicrofeedRetrievalOptions = new SPMicrofeedRetrievalOptions();
		sPMicrofeedRetrievalOptions.IncludedTypes = MicroBlogType.RootPost;
		sPMicrofeedRetrievalOptions.ThreadCount = 1;
		sPMicrofeedRetrievalOptions.PostDefinitionFilter.Add("Microsoft.SharePoint.Microfeed.SharedDocumentFollowerPost");
		sPMicrofeedManager.CurrentUser.DisplayName = listItem.DisplayName;
		sPMicrofeedManager.CurrentUser.EntityURI = new Uri(text);
		sPMicrofeedManager.CurrentUser.LibraryName = listItem.ParentList.Title;
		sPMicrofeedManager.CurrentUser.LibraryUri = new Uri(properties.Web.Site.MakeFullUrl(listItem.ParentList.DefaultViewUrl));
		sPMicrofeedManager.CurrentUser.PictureURI = new Uri(IconUrl(properties.Web, listItem));
		sPMicrofeedManager.CurrentUser.PersonalURI = new Uri(properties.Web.Url);
		sPMicrofeedManager.CurrentUser.Status = SPMicrofeedStatusCode.Success;
		SPMicrofeedThreadCollection myPublishedFeed = sPMicrofeedManager.GetMyPublishedFeed(sPMicrofeedRetrievalOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Recent);
		if (myPublishedFeed.Count == 0)
		{
			SPMicrofeedPostOptions sPMicrofeedPostOptions = new SPMicrofeedPostOptions();
			sPMicrofeedPostOptions.DefinitionName = "Microsoft.SharePoint.Microfeed.SharedDocumentFollowerPost";
			sPMicrofeedPostOptions.PeopleList.Add(properties.UserLoginName);
			sPMicrofeedPostOptions.ContentUri = new Uri(text);
			sPMicrofeedPostOptions.MediaLink = new SPMicrofeedLink();
			sPMicrofeedPostOptions.MediaLink.LinkType = SPMicrofeedLinkType.CustomAction;
			sPMicrofeedPostOptions.MediaLink.Name = SPUtility.GetLocalizedString("$Resources:spscore,SharingFeedPermissionsViewLinkName", null, checked((uint)CultureInfo.CurrentUICulture.LCID));
			sPMicrofeedPostOptions.MediaLink.Href = new Uri(string.Concat(properties.Web.Site.Url, "/_layouts/User.aspx?obj={", listItem.ParentList.ID, "},", listItem.ID, ",LISTITEM&LIST={", listItem.ParentList.ID, "}"));
			sPMicrofeedPostOptions.MediaLink.Description = "Link to permission page";
			sPMicrofeedManager.Post(sPMicrofeedPostOptions);
		}
		else
		{
			SPMicrofeedThread sPMicrofeedThread = myPublishedFeed[0];
			sPMicrofeedManager.AddUserToPostPeopleList(sPMicrofeedThread, sPMicrofeedThread.RootPost, properties.UserLoginName);
		}
		return true;
	}

	private static string IconUrl(SPWeb web, SPListItem item)
	{
		string strUrl = SPUtility.GetLayoutsFolder(web.Site) + "/images/" + SPUtility.MapToIcon(web, item.Name, item.ProgId, IconSize.Size32);
		return web.Site.MakeFullUrl(strUrl);
	}
}

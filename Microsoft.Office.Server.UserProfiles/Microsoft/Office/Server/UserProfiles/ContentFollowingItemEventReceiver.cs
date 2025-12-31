using System;
using System.IO;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class ContentFollowingItemEventReceiver : SPItemEventReceiver
{
	private const string imagesFolder = "/_layouts/images/";

	private const int docNameUrlMediaLink = 0;

	private const int docLibNameUrlMediaLink = 1;

	private const int docIconUrlMediaLink = 2;

	public override void ItemUpdated(SPItemEventProperties properties)
	{
		ULS.SendTraceTag(129117u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Medium, "ContentFollowingItemEventReceiver::ItemUpdated invoked.");
		using (new SPMonitoredScope("ContentFollowingEventReceiver ItemUpdated handler"))
		{
			base.ItemUpdated(properties);
			IssueDocumentFeedUpdate(properties);
			ULS.SendTraceTag(143394u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Medium, "ContentFollowingItemEventReceiver::ItemUpdated executed.");
		}
	}

	private static void IssueDocumentFeedUpdate(SPItemEventProperties properties)
	{
		try
		{
			SPServiceContext context = SPServiceContext.GetContext(properties.Web.Site);
			if (!Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IsAvailable(context))
			{
				ULS.SendTraceTag(2188420u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.High, "ContentFollowingItemEventReceiver::IssueDocumentFeedUpdate - UPA not available");
				return;
			}
			SPMicrofeedManager sPMicrofeedManager = null;
			using (new SPMonitoredScope("ContentFollowingEventReceiver: create an SPMicrofeedManager"))
			{
				sPMicrofeedManager = new SPMicrofeedManager(context, properties.SiteId, properties.Web.ID, properties.ListItemUniqueId, Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(context));
			}
			using (new SPMonitoredScope("ContentFollowingEventReceiver: check whether the document is followed"))
			{
				if (!sPMicrofeedManager.IsPublisher())
				{
					return;
				}
			}
			SPMicrofeedRetrievalOptions sPMicrofeedRetrievalOptions = new SPMicrofeedRetrievalOptions();
			sPMicrofeedRetrievalOptions.IncludedTypes = MicroBlogType.RootPost;
			sPMicrofeedRetrievalOptions.PostDefinitionFilter.Add("Microsoft.SharePoint.Microfeed.ContentModifiedPost");
			sPMicrofeedRetrievalOptions.ContentFormattingOption = SPMicrofeedContentFormattingOption.None;
			sPMicrofeedRetrievalOptions.ThreadCount = 1;
			string uriString = UpdatedItemFullUrl(properties);
			sPMicrofeedManager.CurrentUser.DisplayName = Path.GetFileNameWithoutExtension(properties.AfterUrl);
			sPMicrofeedManager.CurrentUser.EntityURI = new Uri(uriString);
			sPMicrofeedManager.CurrentUser.LibraryName = properties.List.Title;
			sPMicrofeedManager.CurrentUser.LibraryUri = new Uri(properties.Web.Site.MakeFullUrl(properties.List.DefaultViewUrl));
			sPMicrofeedManager.CurrentUser.PersonalURI = new Uri(properties.WebUrl);
			sPMicrofeedManager.CurrentUser.Status = SPMicrofeedStatusCode.Success;
			sPMicrofeedManager.CurrentUser.PictureURI = new Uri(IconUrl(properties, properties.ListItem));
			SPMicrofeedThreadCollection sPMicrofeedThreadCollection = null;
			using (new SPMonitoredScope("ContentFollowingEventReceiver: retrieve the thread"))
			{
				sPMicrofeedThreadCollection = sPMicrofeedManager.GetMyPublishedFeed(sPMicrofeedRetrievalOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Recent);
			}
			if (sPMicrofeedThreadCollection.Count == 0)
			{
				SPMicrofeedPostOptions sPMicrofeedPostOptions = new SPMicrofeedPostOptions();
				sPMicrofeedPostOptions.DefinitionName = "Microsoft.SharePoint.Microfeed.ContentModifiedPost";
				sPMicrofeedPostOptions.PeopleList.Add(properties.UserLoginName);
				sPMicrofeedPostOptions.ContentUri = new Uri(uriString);
				using (new SPMonitoredScope("ContentFollowingEventReceiver: make a new post"))
				{
					sPMicrofeedManager.Post(sPMicrofeedPostOptions);
					return;
				}
			}
			SPMicrofeedThread sPMicrofeedThread = sPMicrofeedThreadCollection[0];
			using (new SPMonitoredScope("ContentFollowingEventReceiver: add a user to the existing post"))
			{
				sPMicrofeedManager.AddUserToPostPeopleList(sPMicrofeedThread, sPMicrofeedThread.RootPost, properties.UserLoginName);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869516u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Unexpected, "ContentFollowingItemEventReceiver.IssueDocumentFeedUpdate :  {0}", ex.ToString());
		}
	}

	private static string UpdatedItemFullUrl(SPItemEventProperties properties)
	{
		string text = properties.AfterUrl;
		if (SPUrlUtility.IsUrlRelative(text))
		{
			text = SPUrlUtility.CombineUrl(properties.WebUrl, text);
		}
		return text;
	}

	private static string IconUrl(SPItemEventProperties properties, SPListItem item)
	{
		string strUrl = "/_layouts/images/" + SPUtility.MapToIcon(properties.Web, item.Name, item.ProgId, IconSize.Size32);
		return properties.Web.Site.MakeFullUrl(strUrl);
	}
}

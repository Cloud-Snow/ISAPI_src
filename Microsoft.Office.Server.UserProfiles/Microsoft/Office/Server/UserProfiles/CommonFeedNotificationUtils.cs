using System;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Social;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal static class CommonFeedNotificationUtils
{
	internal static class Constants
	{
		public const string PlaceHolderBlog = "{Blog}";

		public const string PlaceHolderPost = "{Post}";

		public const string PlaceHolderItem = "{Item}";

		public const string PlaceHolderRating = "{Rating}";

		public const string PlaceHolderLevel = "{Level}";

		public const string PlaceHolderSite = "{Site}";

		public const string PlaceHolderContent = "{Content}";

		public const string LinkFormat = "<a href=\"{0}\">{1}</a>";

		public const string Href_OpenTag = "<a href=\"{0}\">";

		public const string Href_CloseTag = "</a>";

		public static readonly Guid CommunitySite_FeatureId = new Guid("961D6A9C-4388-4cf2-9733-38EE8C89AFD4");
	}

	internal static void AddFeedNotification(SPUser user, SPWeb web, string postDefinitionName, Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions option, SPSocialPostDefinitionDataItem[] definitionDataItems, Uri securityUri)
	{
		try
		{
			SPSocialPostDefinitionData sPSocialPostDefinitionData = new SPSocialPostDefinitionData();
			sPSocialPostDefinitionData.Name = postDefinitionName;
			sPSocialPostDefinitionData.Items = definitionDataItems;
			SPSocialPostCreationData sPSocialPostCreationData = new SPSocialPostCreationData();
			sPSocialPostCreationData.SecurityUris = new Uri[1] { securityUri };
			sPSocialPostCreationData.DefinitionData = sPSocialPostDefinitionData;
			AddFeedNotification(user, web, option, sPSocialPostCreationData);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(2418112u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "FeedNotificationUtils.AddFeedNotification(): exception while building the post: {0}", ex.ToString());
		}
	}

	internal static void AddFeedNotification(SPUser user, SPWeb web, Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions option, SPSocialPostCreationData postCreationData)
	{
		ULS.SendTraceTag(2209869u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommonFeedNotificationUtils.AddFeedNotification(): start feed notification of type: {0}", postCreationData.DefinitionData.Name);
		try
		{
			UserProfile userProfile = GetUserProfile(web, user);
			if (userProfile != null && (userProfile.PersonalSiteCapabilities & PersonalSiteCapabilities.Social) == PersonalSiteCapabilities.Social && userProfile.FeedPrivacyActivity.HasFlag(option))
			{
				SPServiceContext serviceContext = GetServiceContext(web);
				using (new SPServiceContextScope(serviceContext))
				{
					SPSocialFeedManager sPSocialFeedManager = new SPSocialFeedManager(userProfile, serviceContext, user.UserToken);
					sPSocialFeedManager.CreatePost(null, postCreationData);
				}
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(2209870u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "FeedNotificationUtils.AddFeedNotification(): exception while adding feed notification: {0}", ex.ToString());
		}
		ULS.SendTraceTag(2209871u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommonFeedNotificationUtils.AddFeedNotification(): end feed notification of type: {0}", postCreationData.DefinitionData.Name);
	}

	internal static SPSocialPostDefinitionDataItem GetDataItemForListItem(SPWeb web, SPListItem listItem, out string securityUrl, string placeHolder = "{Item}", string newTitle = null, bool useTopicTitle = false)
	{
		securityUrl = string.Format(CultureInfo.InvariantCulture, "{0}?ID={1}", new object[2]
		{
			web.Site.MakeFullUrl(listItem.ParentList.DefaultDisplayFormUrl),
			listItem.ID
		});
		string uriString = securityUrl;
		if (listItem.ParentList.BaseTemplate == SPListTemplateType.DocumentLibrary || listItem.ParentList.BaseTemplate == SPListTemplateType.WebPageLibrary)
		{
			securityUrl = SPUrlUtility.CombineUrl(web.Url, listItem.Url);
		}
		else if (listItem.ParentList.BaseTemplate == SPListTemplateType.DiscussionBoard && listItem.Folder != null)
		{
			securityUrl = SPUrlUtility.CombineUrl(web.Url, listItem.Folder.Url);
		}
		else if (listItem.ParentList.BaseTemplate == SPListTemplateType.Posts)
		{
			securityUrl = web.Url;
		}
		else if (listItem.ParentList.BaseTemplate == SPListTemplateType.PictureLibrary && listItem.File != null && listItem.File.ParentFolder != null)
		{
			securityUrl = securityUrl + "&RootFolder=" + listItem.File.ParentFolder.ServerRelativeUrl;
		}
		if (web.Features[Constants.CommunitySite_FeatureId] != null)
		{
			if (listItem.ContentType.Id.IsChildOf(SPBuiltInContentTypeId.Discussion))
			{
				uriString = SPUrlUtility.CombineUrl(web.Url, "SitePages/" + StringResourceManager.GetStringWithCultureInfo("FeedNotifications_TopicPageName", web.UICulture) + ".aspx?RootFolder=" + HttpUtility.UrlEncode(listItem[SPBuiltInFieldId.FileRef] as string));
			}
			if (listItem.ContentType.Id.IsChildOf(SPBuiltInContentTypeId.Message) || listItem.ContentType.Id.IsChildOf(SPBuiltInContentTypeId.Discussion))
			{
				securityUrl = web.Url;
			}
		}
		string text = string.Empty;
		if (listItem.Fields.Contains(SPBuiltInFieldId.Title) && listItem[SPBuiltInFieldId.Title] != null)
		{
			text = listItem[SPBuiltInFieldId.Title].ToString();
		}
		if (listItem.ContentType.Id.IsChildOf(SPBuiltInContentTypeId.Message))
		{
			if (useTopicTitle)
			{
				try
				{
					int id = Convert.ToInt32(listItem[SPBuiltInFieldId.ParentFolderId], CultureInfo.InvariantCulture);
					SPListItem itemById = listItem.ParentList.GetItemById(id);
					if (itemById[SPBuiltInFieldId.Title] != null)
					{
						text = itemById[SPBuiltInFieldId.Title].ToString();
					}
				}
				catch (FormatException ex)
				{
					ULS.SendTraceTag(2418113u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommonFeedNotificationUtils.AddFeedNotification(): Unable to get parent element id: {0}", ex.ToString());
				}
				catch (InvalidCastException ex2)
				{
					ULS.SendTraceTag(2418114u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommonFeedNotificationUtils.AddFeedNotification(): Unable to get parent element id: {0}", ex2.ToString());
				}
				catch (OverflowException ex3)
				{
					ULS.SendTraceTag(2418115u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommonFeedNotificationUtils.AddFeedNotification(): Unable to get parent element id: {0}", ex3.ToString());
				}
			}
			else
			{
				string previewBody = GetPreviewBody(listItem);
				if (!string.IsNullOrEmpty(previewBody))
				{
					text = previewBody;
				}
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			if (listItem.ContentType.Id.IsChildOf(SPBuiltInContentTypeId.Document) && listItem.Fields.Contains(SPBuiltInFieldId.FileLeafRef) && listItem[SPBuiltInFieldId.FileLeafRef] != null)
			{
				text = listItem[SPBuiltInFieldId.FileLeafRef] as string;
			}
			if (string.IsNullOrEmpty(text))
			{
				text = StringResourceManager.GetStringWithCultureInfo("FeedNotifications_ListItem_NoTitlePlaceholder", CultureInfo.CurrentUICulture);
			}
		}
		if (!string.IsNullOrEmpty(newTitle))
		{
			text = newTitle;
		}
		SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem = new SPSocialPostDefinitionDataItem();
		sPSocialPostDefinitionDataItem.ItemType = SPSocialPostDefinitionDataItemType.Link;
		sPSocialPostDefinitionDataItem.PlaceholderName = placeHolder;
		sPSocialPostDefinitionDataItem.Text = text;
		sPSocialPostDefinitionDataItem.Uri = new Uri(uriString);
		return sPSocialPostDefinitionDataItem;
	}

	internal static SPSocialPostDefinitionDataItem GetDataItemForSite(SPWeb web)
	{
		SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem = new SPSocialPostDefinitionDataItem();
		sPSocialPostDefinitionDataItem.ItemType = SPSocialPostDefinitionDataItemType.Site;
		sPSocialPostDefinitionDataItem.PlaceholderName = "{Site}";
		sPSocialPostDefinitionDataItem.Text = web.Title;
		sPSocialPostDefinitionDataItem.Uri = new Uri(web.Url);
		return sPSocialPostDefinitionDataItem;
	}

	private static string GetPreviewBody(SPListItem listItem)
	{
		string result = string.Empty;
		string text = listItem[SPBuiltInFieldId.Body] as string;
		if (!string.IsNullOrEmpty(text))
		{
			result = HttpUtility.HtmlDecode(text);
			Regex regex = new Regex("<(.|\n)+?>");
			result = regex.Replace(result, "");
			result = result.Trim("\t\r\n \u00a0".ToCharArray());
			result = TrimStringWithEllipsis(result, 50);
		}
		return result;
	}

	private static string TrimStringWithEllipsis(string str, int maxLength)
	{
		string text = str;
		string stringWithCultureInfo = StringResourceManager.GetStringWithCultureInfo("FeedNotifications_Ellipsis", CultureInfo.CurrentUICulture);
		if (maxLength >= stringWithCultureInfo.Length && !string.IsNullOrEmpty(text) && text.Length > maxLength)
		{
			text = text.Substring(0, Math.Max(checked(maxLength - stringWithCultureInfo.Length), 0));
			text += stringWithCultureInfo;
		}
		return text;
	}

	public static SPServiceContext GetServiceContext(SPWeb web)
	{
		SPServiceContext sPServiceContext = null;
		sPServiceContext = SPServiceContext.GetContext(web.Site);
		if (sPServiceContext == null)
		{
			ULS.SendTraceTag(2209872u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "FeedNotificationUtils.GetServiceContext(): Service context is null");
		}
		return sPServiceContext;
	}

	public static UserProfile GetUserProfile(SPWeb web, SPUser user)
	{
		UserProfile userProfile = null;
		try
		{
			SPServiceContext serviceContext = GetServiceContext(web);
			if (serviceContext != null)
			{
				if (UserProfileManager.IsAvailable(serviceContext))
				{
					UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader(serviceContext).GetUserProfileManager();
					if (userProfileManager != null && user != null)
					{
						userProfile = userProfileManager.GetUserProfile(user.LoginName);
						if (userProfile == null)
						{
							ULS.SendTraceTag(2209873u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "FeedNotificationUtils.GetUserProfile(): Cannot create UserProfile object for the current user");
						}
					}
				}
				else
				{
					ULS.SendTraceTag(2209874u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "FeedNotificationUtils.GetUserProfile(): User Profile Manager is not available");
				}
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(2209875u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "FeedNotificationUtils.GetUserProfile(): exception while getting user profile: {0}", ex.ToString());
		}
		catch (UserProfileException ex2)
		{
			ULS.SendTraceTag(2209876u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "FeedNotificationUtils.GetUserProfile(): exception while getting user profile: {0}", ex2.ToString());
		}
		return userProfile;
	}
}

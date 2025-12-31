using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net.Mail;
using System.Security.Principal;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Email;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.UserProfiles.Cache;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[Obsolete("This class is for internal use only.", false)]
public class MBUtilities
{
	private class AsyncReferencePost
	{
		public SPMicrofeedThread Thread;

		public SPMicrofeedPostOptions PostOptions;

		public string webUrl;

		public Guid Correlation;
	}

	private class AtMentionEmailOptions
	{
		public SPMicrofeedPost post;

		public SPMicrofeedThread thread;

		public Dictionary<string, string> templatizedPostContent;

		public MicroBlogEntity mentionedUser;

		public string webUrl;
	}

	private class ReplyNotificationEmailOptions
	{
		public SPMicrofeedPost post;

		public SPMicrofeedThread thread;

		public Dictionary<string, string> templatizedPostContent;

		public string accountsToEmail;

		public MicroBlogEntity rootPostAuthorToEmail;

		public IEnumerable<MicroBlogEntity> mentionedUsers;

		public string webUrl;
	}

	private enum MicroBlogMailMessageType
	{
		ReplyToPost,
		AtMention
	}

	internal class SPSecCatchAccessDeniedException : IDisposable
	{
		private bool m_Disposed;

		private bool m_OrigCatchAccessDeniedValue = SPSecurity.CatchAccessDeniedException;

		public SPSecCatchAccessDeniedException()
		{
			SPSecurity.CatchAccessDeniedException = false;
		}

		protected virtual void OnDisposing()
		{
			SPSecurity.CatchAccessDeniedException = m_OrigCatchAccessDeniedValue;
			m_Disposed = true;
		}

		public void Dispose()
		{
			Dispose(disposing: true);
		}

		protected virtual void Dispose(bool disposing)
		{
			if (!m_Disposed)
			{
				OnDisposing();
				if (disposing)
				{
					GC.SuppressFinalize(this);
				}
			}
		}
	}

	internal static class PermissionsHelper
	{
		public delegate void RunElevatedDelegate();

		public static void RunElevated(SPListItem item, RunElevatedDelegate myDelegate)
		{
			RunElevated(item.Web, myDelegate);
		}

		public static void RunElevated(SPList list, RunElevatedDelegate myDelegate)
		{
			RunElevated(list.ParentWeb, myDelegate);
		}

		public static void RunElevated(SPSite site, RunElevatedDelegate myDelegate)
		{
			using SPWeb web = site.RootWeb;
			RunElevated(web, myDelegate);
		}

		public static void RunElevated(SPWeb web, RunElevatedDelegate myDelegate)
		{
			ULS.SendTraceTag(381008u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "PermissionsHelper.RunElevated: Begin");
			web.ValidateFormDigest();
			SPSecurity.CodeToRunElevated secureCode = myDelegate.Invoke;
			SPSecurity.RunWithElevatedPrivileges(secureCode);
			ULS.SendTraceTag(381009u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "PermissionsHelper.RunElevated: End");
		}
	}

	private const int indexEntityIdentifier_EntityType = 0;

	private const int indexEntityIdentifier_EntitySite = 1;

	private const int indexEntityIdentifier_EntityWeb = 2;

	private const int indexEntityIdentifier_EntityListOrDocid = 3;

	private const int indexEntityIdentifier_EntityPartition = 4;

	private const int entityIdentifier_NumberOfParts = 5;

	private const int indexPostIdentifier_ThreadownerGuid = 5;

	private const int indexPostIdentifier_RootPostId = 6;

	private const int indexPostIdentifier_CurrentPostId = 7;

	private const int postIdentifier_NumberParts = 8;

	private const int indexPostIdentifier_ThreadownerSid = 8;

	private const int postIdentifier_CrossFarmNumberParts = 9;

	internal static Guid HashTagsFieldGuid = new Guid("333B1BC2-0532-4872-96F1-BBBDEAD35A56");

	internal static string HashTagsHTFieldName = "j33b1bc20532487296f1bbbdead35a56";

	internal static Uri GetUriAuthorityForUser(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier postIdentifier, MicroBlogEntity currentUser)
	{
		MicroBlogEntity microBlogEntity = currentUser.UserDictionary.MBEntityFromPostIdentifier(postIdentifier, Microsoft.Office.Server.Microfeed.Lookup.Immediate);
		return microBlogEntity.PersonalURI;
	}

	internal static Uri GetUriAuthorityForSiteId(Guid siteId, string postIdHint, MicroBlogEntity currentUser)
	{
		Uri uri = null;
		SPSite sPSite = null;
		try
		{
			sPSite = new SPSite(siteId);
		}
		catch (FileNotFoundException)
		{
			if (sPSite != null)
			{
				sPSite.Dispose();
				sPSite = null;
			}
		}
		catch (DirectoryNotFoundException)
		{
			if (sPSite != null)
			{
				sPSite.Dispose();
				sPSite = null;
			}
		}
		if (sPSite != null)
		{
			Uri uri2 = new Uri(sPSite.Url);
			uri = new Uri(uri2.GetLeftPart(UriPartial.Authority), UriKind.Absolute);
			ULS.SendTraceTag(2380813u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "GetUriAuthorityForSiteId: Obtained authority URI via SPSiteCache {0}:{1}", siteId, uri);
			sPSite.Dispose();
		}
		else
		{
			ULS.SendTraceTag(2380814u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "GetUriAuthorityForSiteId: Could not get authority via SPSiteCache, attempting SDS for SiteId {0}", siteId);
			try
			{
				IEnumerable<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities = currentUser.GetFollowedEntities(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Site);
				Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheEntity = followedEntities.FirstOrDefault((Microsoft.Office.Server.FeedCache.FeedCacheEntity entity) => entity.SiteID == siteId);
				if (feedCacheEntity != null)
				{
					uri = new Uri(feedCacheEntity.ParentWebUrl);
					ULS.SendTraceTag(2380815u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "GetUriAuthorityForSiteId: Obtained authority URI via SDS {0}:{1}", siteId, uri);
				}
				else if (!string.IsNullOrEmpty(postIdHint))
				{
					ULS.SendTraceTag(2461848u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "GetUriAuthorityForSiteId: Could not get authority via Social list, attempting refMention search for postId {0}", postIdHint);
					string strQuery = string.Format(CultureInfo.InvariantCulture, "<Where><And><Eq><FieldRef Name=\"ReferenceID\"/><Value Type=\"Text\">{0}</Value></Eq><Eq><FieldRef Name=\"MicroBlogType\"/><Value Type=\"Integer\">{1}</Value></Eq></And></Where>", new object[2] { postIdHint, 16 });
					IEnumerable<SPMicrofeedPost> publishedMicroBlogItems = currentUser.GetPublishedFeed().GetPublishedMicroBlogItems(new SPMicrofeedRetrievalOptions
					{
						CurrentUser = currentUser,
						IncludedTypes = MicroBlogType.RefMention,
						IsPublicView = false
					}, strQuery, Microsoft.Office.Server.Microfeed.MicrofeedConstants.FieldList_RefMentionHack);
					SPMicrofeedPost sPMicrofeedPost = publishedMicroBlogItems.FirstOrDefault();
					if (sPMicrofeedPost != null)
					{
						if (!string.IsNullOrEmpty(sPMicrofeedPost.RemoteLocation))
						{
							ULS.SendTraceTag(2461849u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "GetUriAuthorityForSiteId: Found refMention for referenceId {0}. RemoteLocation={1}", postIdHint, sPMicrofeedPost.RemoteLocation);
							uri = new Uri(sPMicrofeedPost.RemoteLocation);
						}
						else
						{
							ULS.SendTraceTag(2461850u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "GetUriAuthorityForSiteId: Found refMention for referenceId {0}, but remote location is not set, data likey originated in Beta2", postIdHint);
						}
					}
					else
					{
						ULS.SendTraceTag(2461851u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "GetUriAuthorityForSiteId: Could not find refMention for referenceId {0}. ID={1}", postIdHint, sPMicrofeedPost.ID);
					}
				}
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(2380817u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "GetUriAuthorityForSiteId: Unexpected error determining authority for SiteId {0}. Exception: {1}. Stack Trace: {2}", siteId, ex3.Message, ex3.StackTrace);
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorPublishedFeedListNotFound);
			}
		}
		if (uri == null)
		{
			ULS.SendTraceTag(2380816u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "GetUriAuthorityForSiteId: Could not determine site authority for SiteId {0}", siteId);
		}
		return uri;
	}

	internal static string SerializeUrlForStorage(string url)
	{
		if (string.IsNullOrEmpty(url))
		{
			return url;
		}
		return SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(url);
	}

	internal static Uri DeserializeUrlFromStorage(Uri url)
	{
		if (url == null || !url.IsAbsoluteUri)
		{
			return url;
		}
		string uriString = DeserializeUrlFromStorage(url.ToString(), ServerApplication.CurrentUrlZone);
		return new Uri(uriString);
	}

	internal static Uri DeserializeUrlFromStorage(Uri url, SPUrlZone zone)
	{
		if (url == null || !url.IsAbsoluteUri)
		{
			return url;
		}
		string uriString = DeserializeUrlFromStorage(url.ToString(), zone);
		return new Uri(uriString);
	}

	internal static string DeserializeUrlFromStorage(string url)
	{
		return DeserializeUrlFromStorage(url, ServerApplication.CurrentUrlZone);
	}

	internal static string DeserializeUrlFromStorage(string url, SPUrlZone zone)
	{
		if (string.IsNullOrEmpty(url))
		{
			return url;
		}
		try
		{
			return SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(url, zone);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2470927u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMBUtilities.DeserializeUrlFromStorage  Exception:[{0}], Url : {1}", ex.ToString(), url);
			return url;
		}
	}

	internal static string GetViewXmlForFieldList(string[] fieldList)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (string text in fieldList)
		{
			stringBuilder.Append("<FieldRef Name=\"" + text + "\" />");
		}
		return stringBuilder.ToString();
	}

	internal static void ValidatePostURI(Uri uri)
	{
		if (uri.IsAbsoluteUri && (uri.Scheme.Equals("http", StringComparison.OrdinalIgnoreCase) || uri.Scheme.Equals("https", StringComparison.OrdinalIgnoreCase)))
		{
			return;
		}
		ULS.SendTraceTag(2396488u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MBUtilities.ValidatePostURI URI is invalid for posting: [{0}]", uri.OriginalString);
		throw new MicrofeedException(SPMicrofeedStatusCode.InvalidUriInPostOptions);
	}

	public static SPListItem GetItemById(SPList list, int itemId)
	{
		string[] fieldList_Default = Microsoft.Office.Server.Microfeed.MicrofeedConstants.FieldList_Default;
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = $"<Where><Eq><FieldRef Name=\"ID\"></FieldRef><Value Type=\"Integer\">{itemId}</Value></Eq></Where>";
		sPQuery.RowLimit = 1u;
		sPQuery.ViewFields = GetViewXmlForFieldList(fieldList_Default);
		sPQuery.ViewFieldsOnly = false;
		sPQuery.ExpandUserField = true;
		sPQuery.DatesInUtc = true;
		sPQuery.ViewAttributes = "Scope=\"Recursive\"";
		SPListItemCollection items = list.GetItems(sPQuery);
		try
		{
			if (items.Count > 0)
			{
				return items[0];
			}
			ULS.SendTraceTag(1099844u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Unable to located MicroFeedPost item id {0} in list : {1}", itemId, list.DefaultViewUrl);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1099845u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMBUtilities.GetItemById  Exception:[{0}], ItemId : {1}, List : {2}", ex.ToString(), itemId, list.DefaultViewUrl);
		}
		return null;
	}

	public static DateTime GetUTCDateTimeFromListItem(SPListItem item, Guid fieldId, bool isAlreadyInUtc)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (item[fieldId] != null)
		{
			if (isAlreadyInUtc)
			{
				return new DateTime(((DateTime)item[fieldId]).Ticks, DateTimeKind.Utc);
			}
			DateTime date = new DateTime(((DateTime)item[fieldId]).Ticks, DateTimeKind.Local);
			return item.Web.RegionalSettings.TimeZone.LocalTimeToUTC(date);
		}
		return DateTime.MinValue;
	}

	internal static void Validate_ServiceContext(ref SPServiceContext context, string LogString)
	{
		if (context == null)
		{
			ULS.SendTraceTag(635270u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "{0}: NoServiceContext", LogString);
			throw new MicrofeedException(SPMicrofeedStatusCode.NoServiceContext);
		}
	}

	internal static void Validate_UserProfile(ref UserProfile userProfile, string LogString)
	{
		if (userProfile == null)
		{
			ULS.SendTraceTag(648284u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "{0}: ServerErrorUnableToFetchUserProfile", LogString);
			throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
		}
	}

	internal static void Validate_PersonalSite(SPSite PersonalSite, string LogString)
	{
		Validate_PersonalSite(PersonalSite, LogString, SPMicrofeedStatusCode.ErrorPersonalSiteNotFound);
	}

	internal static void Validate_PersonalSite(SPSite PersonalSite, string LogString, SPMicrofeedStatusCode MBStatus)
	{
		if (PersonalSite == null)
		{
			ULS.SendTraceTag(635272u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "{0}: {1}", LogString, MBStatus.ToString());
			throw new MicrofeedException(MBStatus);
		}
	}

	internal static SPList GetPublishedFeedListHelper(SPWeb web, string relativeUrl = "/Lists/PublishedFeed")
	{
		return GetPublishedFeedListPrivate(web, relativeUrl);
	}

	private static SPList GetPublishedFeedListPrivate(SPWeb web, string relativeUrl)
	{
		string text = web.Url.TrimEnd('/') + relativeUrl;
		try
		{
			SPList list = web.GetList(text);
			if (list == null)
			{
				throw new UnauthorizedAccessException("NullList");
			}
			return list;
		}
		catch (FileNotFoundException ex)
		{
			ULS.SendTraceTag(788112u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MBUtilities.GetPublishedFeedListPrivate({0}) Exception:[{1}]", text.ToString(), ex.ToString());
			throw new FileNotFoundException(text.ToString(), ex);
		}
		catch (UnauthorizedAccessException ex2)
		{
			ULS.SendTraceTag(788109u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.GetPublishedFeedListPrivate({0}) Exception:[{1}]", text.ToString(), ex2.ToString());
			throw new UnauthorizedAccessException(text.ToString(), ex2);
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(788110u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.GetPublishedFeedListPrivate({0}) Exception:[{1}]", text.ToString(), ex3.ToString());
			throw;
		}
	}

	internal static string GetAskMeAboutUrl(string accountName, string displayName, Guid termGuid, string termName, string mySiteHostUrl)
	{
		string text = UrlUtility.EnsureTrailingSlash(mySiteHostUrl) + "default.aspx";
		text = text + "?" + SPHttpUtility.UrlKeyValueEncode("MentionPerson", accountName);
		text = text + "&" + SPHttpUtility.UrlKeyValueEncode("MentionPersonName", displayName);
		return text + "&" + SPHttpUtility.UrlKeyValueEncode("TagID", termGuid.ToString("D")) + "&" + SPHttpUtility.UrlKeyValueEncode("TagText", termName);
	}

	internal static void UpdateSPAppPostCreationSource(ref string postSource, ref Uri postSourceUri)
	{
		if (Microsoft.Office.Server.UserProfiles.SPS2SAppContext.IsOAuthRequest)
		{
			if (!Microsoft.Office.Server.UserProfiles.SPS2SAppContext.HasFullControl)
			{
				string keyOrValueToEncode = string.Empty;
				if (postSourceUri != null)
				{
					ValidatePostURI(postSourceUri);
					keyOrValueToEncode = postSourceUri.OriginalString;
				}
				SPAppPrincipal appPrincipal = SPAppRequestContext.Current.GetAppPrincipal(SPServiceContext.Current);
				if (appPrincipal == null)
				{
					ULS.SendTraceTag(2381283u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.UpdateSPAppPostCreationSource : appPrincipal is null, appindentifier = '{0}'", SPAppRequestContext.Current.AppIdentifier);
					throw new InvalidOperationException();
				}
				postSource = appPrincipal.DisplayName;
				keyOrValueToEncode = string.Format(CultureInfo.InvariantCulture, "{0}?{1}={2}&{3}={4}&{5}={6}", "AppSourceRedirect.aspx", SPHttpUtility.UrlKeyValueEncode("AppPrincipal"), SPHttpUtility.UrlKeyValueEncode(SPAppRequestContext.Current.AppIdentifier), SPHttpUtility.UrlKeyValueEncode("PostSourceUri"), SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode), SPHttpUtility.UrlKeyValueEncode("AppTitle"), SPHttpUtility.UrlKeyValueEncode(appPrincipal.DisplayName));
				postSourceUri = new Uri(keyOrValueToEncode, UriKind.Relative);
			}
		}
		else if (postSourceUri != null)
		{
			ValidatePostURI(postSourceUri);
		}
	}

	internal static void UpdatePostSourceUriToAbsoluteForFeed(SPMicrofeedPost post, string prefixUrl)
	{
		if (!(post == null) && !string.IsNullOrWhiteSpace(prefixUrl) && !(post.PostSourceUri == null) && post.PostSourceUri.OriginalString.StartsWith("AppSourceRedirect.aspx", StringComparison.OrdinalIgnoreCase))
		{
			post.PostSourceUri = new Uri(prefixUrl + SPUtility.RELATIVE_LAYOUTS_LATESTVERSION + post.PostSourceUri.OriginalString);
		}
	}

	internal static string UserProfileFeedIdentifier(SPWeb web, Guid partitionID)
	{
		string result = string.Empty;
		try
		{
			SPList publishedFeedListHelper = GetPublishedFeedListHelper(web);
			string[] value = new string[2]
			{
				SerializeUrlForStorage(web.Site.Url),
				EntityGuidsToIdentifier(MicroBlogEntityType.User, web.Site.ID, web.ID, publishedFeedListHelper.ID, partitionID)
			};
			result = string.Join(";", value);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1122583u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.UserProfileFeedIdentifier Exception:[{0}]", ex.ToString());
		}
		return result;
	}

	internal static bool FeedIdentifier(string feedIdentifier, ref string siteUrl, ref string entityIdentifier)
	{
		if (string.IsNullOrWhiteSpace(feedIdentifier))
		{
			return false;
		}
		string[] array = feedIdentifier.Split(';');
		if (array.Length == 2)
		{
			siteUrl = array[0];
			entityIdentifier = array[1];
			return true;
		}
		ULS.SendTraceTag(1680321u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MBUtilities.FeedIdentifier Error: InvalidFeedIdentifier [{0}]", feedIdentifier);
		return false;
	}

	internal static string EntityGuidsToIdentifier(MicroBlogEntityType EntityType, Guid siteID, Guid webID, Guid uniqueID, Guid partitionID)
	{
		string[] array = new string[5];
		int num = (int)EntityType;
		array[0] = num.ToString("D", CultureInfo.InvariantCulture);
		array[1] = siteID.ToString("N");
		array[2] = webID.ToString("N");
		array[3] = uniqueID.ToString("N");
		array[4] = partitionID.ToString("N");
		string[] value = array;
		return string.Join('.'.ToString(), value);
	}

	internal static bool EntityGuidsFromIdentifier(string entityIdentifier, ref MicroBlogEntityType EntityType, ref Guid SiteID, ref Guid WebID, ref Guid UniqueID, ref Guid PartitionID)
	{
		if (!string.IsNullOrWhiteSpace(entityIdentifier))
		{
			try
			{
				string[] array = entityIdentifier.Split('.');
				if (array.Length > 1 && int.TryParse(array[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out var result))
				{
					EntityType = (MicroBlogEntityType)result;
					if (Enum.IsDefined(typeof(MicroBlogEntityType), EntityType) && Guid.TryParse(array[1], out SiteID) && array.Length >= 5)
					{
						return Guid.TryParse(array[2], out WebID) && Guid.TryParse(array[3], out UniqueID) && Guid.TryParse(array[4], out PartitionID);
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2451154u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MBUtilities.EntityGuidsFromIdentifier Error: InvalidEntityIdentifier [{0}], {1}", entityIdentifier, ex.ToString());
			}
		}
		return false;
	}

	internal static Microsoft.Office.Server.FeedCache.FeedCacheEntity FeedCacheEntityFromUserData(Microsoft.Office.Server.UserProfiles.Cache.UserData userData)
	{
		string siteUrl = null;
		string entityIdentifier = null;
		MicroBlogEntityType EntityType = MicroBlogEntityType.None;
		Guid SiteID = Guid.Empty;
		Guid WebID = Guid.Empty;
		Guid PartitionID = Guid.Empty;
		Guid UniqueID = Guid.Empty;
		if (string.IsNullOrWhiteSpace(userData.FeedIdentifier))
		{
			ULS.SendTraceTag(1642764u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "FeedCacheEntityFromUserData: Feed identifier is null or empty");
			return null;
		}
		if (!FeedIdentifier(userData.FeedIdentifier, ref siteUrl, ref entityIdentifier))
		{
			ULS.SendTraceTag(1642765u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "FeedCacheEntityFromUserData: Feed identifier can't be parsed");
			return null;
		}
		if (!EntityGuidsFromIdentifier(entityIdentifier, ref EntityType, ref SiteID, ref WebID, ref UniqueID, ref PartitionID))
		{
			ULS.SendTraceTag(1642766u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "FeedCacheEntityFromUserData: Unable to extract guid from identifier");
			return null;
		}
		return new Microsoft.Office.Server.FeedCache.FeedCacheEntity((Microsoft.Office.Server.FeedCache.FeedCacheEntityType)EntityType, SiteID, WebID, UniqueID, Guid.Empty, siteUrl, PartitionID);
	}

	internal static Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat EntityFormatFromIdentifier(string entityIdentifier, ref MicroBlogEntityType EntityType, ref Guid SiteID, ref Guid WebID, ref Guid UniqueID, ref Guid PartitionID)
	{
		Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat microBlogEntityIdentifierFormat = Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat.Invalid;
		if (!string.IsNullOrWhiteSpace(entityIdentifier))
		{
			if (EntityGuidsFromIdentifier(entityIdentifier, ref EntityType, ref SiteID, ref WebID, ref UniqueID, ref PartitionID))
			{
				microBlogEntityIdentifierFormat = Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat.DottedGuid;
			}
			else if (Enum.IsDefined(typeof(MicroBlogEntityType), EntityType) && SiteID != Guid.Empty)
			{
				UniqueID = SiteID;
				SiteID = Guid.Empty;
				microBlogEntityIdentifierFormat = Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat.CacheSocialGraph;
			}
			else if (SPUrlUtility.IsUrlFull(entityIdentifier))
			{
				microBlogEntityIdentifierFormat = Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat.SiteUrl;
				EntityType = MicroBlogEntityType.Site;
			}
			else
			{
				microBlogEntityIdentifierFormat = Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat.AccountName;
				EntityType = MicroBlogEntityType.User;
			}
		}
		if (microBlogEntityIdentifierFormat == Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat.Invalid)
		{
			ULS.SendTraceTag(1680323u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MBUtilities.EntityFormatFromIdentifer Error: InvalidEntityIdentifier [{0}]", entityIdentifier);
		}
		return microBlogEntityIdentifierFormat;
	}

	internal static bool IsDottedGuidIdentifier(string mbeIdentifier)
	{
		MicroBlogEntityType EntityType = MicroBlogEntityType.None;
		Guid SiteID = Guid.Empty;
		Guid WebID = Guid.Empty;
		Guid PartitionID = Guid.Empty;
		Guid UniqueID = Guid.Empty;
		return Microsoft.Office.Server.Microfeed.MicroBlogEntityIdentifierFormat.DottedGuid == EntityFormatFromIdentifier(mbeIdentifier, ref EntityType, ref SiteID, ref WebID, ref UniqueID, ref PartitionID);
	}

	internal static string ToPostIdentifier(MicroBlogEntity mbThreadOwner, Guid mbPostUniqueID, int mbRootPostID, int mbPostID)
	{
		if (!MicroBlogEntity.IsNullOrPlaceholder(mbThreadOwner))
		{
			return ToPostIdentifier(mbThreadOwner.Identifier, mbThreadOwner.SID, mbPostUniqueID, mbRootPostID, mbPostID);
		}
		ULS.SendTraceTag(1577176u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MBUtilities.ToPostIdentifier Entity {0}, unresolved", mbThreadOwner.AccountName);
		return mbThreadOwner.Identifier;
	}

	internal static string ToPostIdentifier(string mbThreadOwnerID, string mbThreadOwnerSID, Guid mbPostUniqueID, int mbRootPostID, int mbPostID)
	{
		string[] value = new string[5]
		{
			mbThreadOwnerID,
			mbPostUniqueID.ToString("N"),
			mbRootPostID.ToString("D", CultureInfo.InvariantCulture),
			mbPostID.ToString("D", CultureInfo.InvariantCulture),
			mbThreadOwnerSID
		};
		return string.Join('.'.ToString(), value);
	}

	internal static bool FromPostIdentifier(string identifier, ref string mbThreadOwnerID, ref string mbThreadOwnerSID, ref Guid mbPostUniqueID, ref int mbRootPostID, ref int mbPostID, ref MicroBlogEntityType entityType, ref Guid siteID, ref Guid webID, ref Guid uniqueID, ref Guid partitionID)
	{
		if (!string.IsNullOrWhiteSpace(identifier))
		{
			string identifierFromAccountNameAndPostId = GetIdentifierFromAccountNameAndPostId(identifier);
			if (!string.IsNullOrEmpty(identifierFromAccountNameAndPostId))
			{
				identifier = identifierFromAccountNameAndPostId;
			}
			string[] array = identifier.Split('.');
			if (array.Length >= 5)
			{
				string[] value = new string[5]
				{
					array[0],
					array[1],
					array[2],
					array[3],
					array[4]
				};
				mbThreadOwnerID = string.Join('.'.ToString(), value);
				if (EntityGuidsFromIdentifier(mbThreadOwnerID, ref entityType, ref siteID, ref webID, ref uniqueID, ref partitionID))
				{
					mbThreadOwnerSID = "1";
					if (array.Length >= 8 && Guid.TryParse(array[5], out mbPostUniqueID))
					{
						mbRootPostID = int.Parse(array[6], CultureInfo.InvariantCulture);
						mbPostID = int.Parse(array[7], CultureInfo.InvariantCulture);
						if (array.Length >= 9)
						{
							mbThreadOwnerSID = array[8];
						}
						return true;
					}
				}
			}
		}
		return false;
	}

	private static string GetIdentifierFromAccountNameAndPostId(string identifier)
	{
		string[] array = identifier.Split(';');
		if (array.Length == 2)
		{
			string accountName = array[0];
			if (!int.TryParse(array[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out var result))
			{
				ULS.SendTraceTag(2430082u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MBUtilities.GetIdentifierFromAccountNameAndPostId Post ID could not be parsed as an integer.");
				throw new MicrofeedException(SPMicrofeedStatusCode.InvalidItemId);
			}
			UserProfile userProfile = GetUserProfile(accountName, null);
			MicroBlogEntity microBlogEntity = new MicroBlogEntity(userProfile);
			using (new SPMonitoredScope("MBUtilities - get thread ID from account name and post id : MBUtilities.GetIdentifierFromAccountNameAndPostId"))
			{
				try
				{
					using (new SPSecCatchAccessDeniedException())
					{
						using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
						SPWeb web = sPMicrofeedStoreContextWrapper.Store.WebCache.GetWeb(microBlogEntity.PersonalURI.AbsoluteUri, elevated: false);
						Validate_PersonalSite(web.Site, "MBUtilities.GetIdentifierFromAccountNameAndPostId");
						SPList publishedList = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetPublishedList(microBlogEntity.PersonalURI.AbsoluteUri, web);
						SPListItem itemById = publishedList.GetItemById(result);
						return ToPostIdentifier(microBlogEntity, itemById.UniqueId, itemById.ID, itemById.ID);
					}
				}
				catch (UnauthorizedAccessException ex)
				{
					ULS.SendTraceTag(1955267u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MBUtilities.GetIdentifierFromAccountNameAndPostId InsufficientPermissions Exception:[{0}]", ex.ToString());
					throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions, ex);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1955268u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MBUtilities.GetIdentifierFromAccountNameAndPostId Exception:[{0}]", ex2.ToString());
					throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogList_Error_ExecutingQuery, ex2);
				}
			}
		}
		ULS.SendTraceTag(1955269u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MBUtilities.GetIdentifierFromAccountNameAndPostId ID not formatted as accountname;postid");
		return null;
	}

	internal static string CreateUniqueID(MicroBlogEntity mbEntity)
	{
		if (mbEntity.IsContent(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
		{
			return CreateUniqueID(mbEntity.SiteID, mbEntity.WebID, mbEntity.UniqueID);
		}
		return mbEntity.UniqueID.ToString("N");
	}

	internal static string CreateUniqueID(UserProfile userProfile)
	{
		if (userProfile != null)
		{
			return CreateUniqueID(userProfile.ID);
		}
		return string.Empty;
	}

	internal static string CreateUniqueID(Microsoft.Office.Server.UserProfiles.Cache.UserData miniUserProfile)
	{
		if (miniUserProfile != null)
		{
			return CreateUniqueID(miniUserProfile.UserID);
		}
		return string.Empty;
	}

	internal static string CreateUniqueID(Guid? entityUniqueID)
	{
		if (entityUniqueID.HasValue)
		{
			return entityUniqueID.Value.ToString("N");
		}
		return Guid.Empty.ToString("N");
	}

	internal static string CreateUniqueID(Guid siteID, Guid webID, Guid entityUniqueID)
	{
		string[] value = new string[3]
		{
			siteID.ToString("N"),
			webID.ToString("N"),
			entityUniqueID.ToString("N")
		};
		return string.Join('.'.ToString(), value);
	}

	internal static string CreateSocialGraphCacheIdentifier(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Guid? userProfileDbUniqueId = null)
	{
		string text = ((int)entity.EntityType).ToString("D", CultureInfo.InvariantCulture);
		string empty = string.Empty;
		return string.Concat(str2: entity.EntityType switch
		{
			Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User => CreateUniqueID(userProfileDbUniqueId), 
			Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Tag => CreateUniqueID(entity.ListOrUniqueID), 
			_ => CreateUniqueID(entity.SiteID, entity.WebID, entity.ListOrUniqueID), 
		}, str0: text, str1: '.'.ToString());
	}

	internal static string CreateSocialGraphCacheIdentifier(Microsoft.Office.Server.UserProfiles.Cache.UserData miniUserProfile)
	{
		string text = 1.ToString("D", CultureInfo.InvariantCulture);
		string text2 = (text2 = CreateUniqueID(miniUserProfile.UserID));
		return text + '.' + text2;
	}

	internal static string CreateSocialGraphCacheIdentifier(UserProfile fullUserProfile)
	{
		string text = 1.ToString("D", CultureInfo.InvariantCulture);
		string text2 = (text2 = CreateUniqueID(fullUserProfile.ID));
		return text + '.' + text2;
	}

	internal static string EntityIdentifier(MicroBlogEntity mbEntity)
	{
		return EntityGuidsToIdentifier(mbEntity.EntityType, mbEntity.SiteID, mbEntity.WebID, mbEntity.UniqueID, mbEntity.PartitionID);
	}

	internal static string EntityIdentifier(FollowedItem followedItem, Guid partitionID)
	{
		switch (followedItem.ItemType)
		{
		case FollowedItemType.Document:
			return EntityGuidsToIdentifier(MicroBlogEntityType.Document, followedItem.SiteId, followedItem.WebId, followedItem.ListId, partitionID);
		case FollowedItemType.Site:
			return EntityGuidsToIdentifier(MicroBlogEntityType.Site, followedItem.SiteId, followedItem.WebId, followedItem.ListId, partitionID);
		default:
			ULS.SendTraceTag(1361600u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.EntityIdentifier() invalid FollowedItem type {0}", followedItem.ItemType.ToString());
			throw new MicrofeedException(SPMicrofeedStatusCode.UnexpectedEntityType);
		}
	}

	internal static string GetTagProfilePageUrl(string mySiteHostUrl)
	{
		string result = null;
		if (!string.IsNullOrEmpty(mySiteHostUrl))
		{
			result = UrlUtility.EnsureTrailingSlash(mySiteHostUrl) + SPUtility.ContextLayoutsFolder + "/HashTagProfile.aspx";
		}
		return result;
	}

	internal static string ComposeTagProfileUrl(string tagProfileUrl, Guid termId)
	{
		return tagProfileUrl + string.Format(CultureInfo.InvariantCulture, "?TermID={0}", new object[1] { Uri.EscapeDataString(termId.ToString()) });
	}

	internal static UserProfile GetUserProfile(string accountName, SPServiceContext context, MicrofeedLookupUserProfile lookupBy = MicrofeedLookupUserProfile.ByAccountName)
	{
		bool isFullProfile;
		return GetUserProfile(accountName, context, lookupBy, out isFullProfile);
	}

	internal static UserProfile GetUserProfile(string accountName, SPServiceContext context, MicrofeedLookupUserProfile lookupBy, out bool isFullProfile)
	{
		using (new SPMonitoredScope("GetUserProfile( " + ((accountName == null) ? "" : accountName) + " )"))
		{
			isFullProfile = false;
			if (context == null)
			{
				context = SPServiceContext.Current;
			}
			Validate_ServiceContext(ref context, "GetUserProfile");
			UserProfileManager userProfileManager = null;
			ProfileLoader profileLoader = null;
			if (accountName == null)
			{
				if (lookupBy != MicrofeedLookupUserProfile.ByAccountName)
				{
					throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
				}
				profileLoader = ProfileLoader.GetProfileLoader(context);
				if (profileLoader == null)
				{
					throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
				}
				userProfileManager = profileLoader.GetUserProfileManager();
				if (userProfileManager == null)
				{
					throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
				}
				accountName = userProfileManager.strCurrentAccountName;
				UserProfile userProfile = profileLoader.GetUserProfile();
				Validate_UserProfile(ref userProfile, "GetUserProfile");
				return userProfile;
			}
			if (lookupBy == MicrofeedLookupUserProfile.ByAccountName)
			{
				profileLoader = ProfileLoader.GetProfileLoader(context);
				if (profileLoader == null)
				{
					throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
				}
				userProfileManager = profileLoader.GetUserProfileManager();
				if (userProfileManager == null)
				{
					throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
				}
				if (string.Equals(accountName, userProfileManager.strCurrentAccountName, StringComparison.OrdinalIgnoreCase) && profileLoader.IsUserProfileLoaded)
				{
					UserProfile userProfile2 = profileLoader.GetUserProfile();
					isFullProfile = true;
					Validate_UserProfile(ref userProfile2, "GetUserProfile");
					return userProfile2;
				}
			}
			List<string> list = new List<string>();
			list.Add(accountName);
			List<UserProfile> userProfiles = GetUserProfiles(list, context, userProfileManager, lookupBy);
			if (userProfiles.Count > 0)
			{
				UserProfile userProfile3 = userProfiles[0];
				Validate_UserProfile(ref userProfile3, "GetUserProfile");
				return userProfile3;
			}
			ULS.SendTraceTag(1680325u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MBUtilities.GetUserProfile Error: UserProfileNotFound for account [{0}]", accountName);
			throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
		}
	}

	internal static List<UserProfile> GetUserProfiles(List<string> accountList, SPServiceContext context, UserProfileManager profileManager = null, MicrofeedLookupUserProfile lookupBy = MicrofeedLookupUserProfile.ByAccountName)
	{
		using (new SPMonitoredScope("GetUserProfiles( " + accountList.Count + " )"))
		{
			if (accountList.Count > 0)
			{
				if (profileManager == null)
				{
					if (context == null)
					{
						context = SPServiceContext.Current;
					}
					Validate_ServiceContext(ref context, "GetUserProfiles");
					profileManager = ProfileLoader.GetProfileLoader(context).GetUserProfileManager();
					if (profileManager == null)
					{
						throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
					}
				}
				long lFailedCount = 0L;
				switch (lookupBy)
				{
				case MicrofeedLookupUserProfile.ByAccountName:
					return Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfilesByAccount(profileManager, accountList, includeNullsForUnresolvableUsers: true, ref lFailedCount);
				case MicrofeedLookupUserProfile.ByEmail:
					return Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfilesByEmail(profileManager, accountList, includeNullsForUnresolvableUsers: true, ref lFailedCount);
				case MicrofeedLookupUserProfile.BySid:
				{
					List<byte[]> list = new List<byte[]>();
					foreach (string account in accountList)
					{
						SecurityIdentifier securityIdentifier = new SecurityIdentifier(account);
						byte[] array = new byte[securityIdentifier.BinaryLength];
						securityIdentifier.GetBinaryForm(array, 0);
						list.Add(array);
					}
					return Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfilesBySID(profileManager, list, includeNullsForUnresolvableUsers: true, ref lFailedCount);
				}
				}
			}
			return new List<UserProfile>();
		}
	}

	internal static List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetUserData(List<string> accountList, SPServiceContext context, UserProfileManager profileManager = null, MicrofeedLookupUserProfile lookupBy = MicrofeedLookupUserProfile.ByAccountName)
	{
		using (new SPMonitoredScope("GetUserData( " + accountList.Count + " )"))
		{
			if (accountList.Count > 0)
			{
				if (profileManager == null)
				{
					if (context == null)
					{
						context = SPServiceContext.Current;
					}
					Validate_ServiceContext(ref context, "GetUserData");
					profileManager = ProfileLoader.GetProfileLoader(context).GetUserProfileManager();
					if (profileManager == null)
					{
						throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
					}
				}
				switch (lookupBy)
				{
				case MicrofeedLookupUserProfile.ByAccountName:
					return Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserDataByAccount(profileManager, accountList);
				case MicrofeedLookupUserProfile.ByEmail:
					return Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserDataByEmail(profileManager, accountList);
				case MicrofeedLookupUserProfile.BySid:
				{
					List<byte[]> list = new List<byte[]>();
					foreach (string account in accountList)
					{
						SecurityIdentifier securityIdentifier = new SecurityIdentifier(account);
						byte[] array = new byte[securityIdentifier.BinaryLength];
						securityIdentifier.GetBinaryForm(array, 0);
						list.Add(array);
					}
					return Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserDataBySID(profileManager, list);
				}
				}
			}
			return new List<Microsoft.Office.Server.UserProfiles.Cache.UserData>();
		}
	}

	internal static List<UserProfile> GetUserProfiles(List<long> recordIdList, SPServiceContext context, UserProfileManager profileManager = null)
	{
		using (new SPMonitoredScope("GetUserProfiles( " + recordIdList.Count + " )"))
		{
			if (recordIdList.Count > 0)
			{
				if (profileManager == null)
				{
					if (context == null)
					{
						context = SPServiceContext.Current;
					}
					Validate_ServiceContext(ref context, "GetUserProfiles");
					profileManager = ProfileLoader.GetProfileLoader(context).GetUserProfileManager();
					if (profileManager == null)
					{
						throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
					}
				}
				long lFailedCount = 0L;
				return Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfiles(profileManager, recordIdList, includeNullsForUnresolvableUsers: true, ref lFailedCount);
			}
			return new List<UserProfile>();
		}
	}

	internal static List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetUserData(List<long> recordIdList, SPServiceContext context, UserProfileManager profileManager = null)
	{
		using (new SPMonitoredScope("GetUserData( " + recordIdList.Count + " )"))
		{
			if (recordIdList.Count > 0)
			{
				if (profileManager == null)
				{
					if (context == null)
					{
						context = SPServiceContext.Current;
					}
					Validate_ServiceContext(ref context, "GetUserData");
					profileManager = ProfileLoader.GetProfileLoader(context).GetUserProfileManager();
					if (profileManager == null)
					{
						throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
					}
				}
				return Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserData(profileManager, recordIdList);
			}
			return new List<Microsoft.Office.Server.UserProfiles.Cache.UserData>();
		}
	}

	internal static bool IsSameServer(Uri a, Uri b)
	{
		return string.Compare(GetServerUrl(a), GetServerUrl(b), StringComparison.OrdinalIgnoreCase) == 0;
	}

	internal static string GetServerUrl(Uri url)
	{
		return url.GetLeftPart(UriPartial.Authority);
	}

	internal static string UriToString(Uri uri)
	{
		if (uri != null)
		{
			if (uri.IsAbsoluteUri)
			{
				return uri.AbsoluteUri;
			}
			return uri.ToString();
		}
		return string.Empty;
	}

	internal static Uri StringToUri(string uriString, UriKind uriKind = UriKind.Absolute)
	{
		try
		{
			if (!string.IsNullOrWhiteSpace(uriString))
			{
				return new Uri(uriString, uriKind);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1434336u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroblogUtilities.StringToUri Invalid Uri : \"{0}\", Exception :[{1}]", uriString, ex.ToString());
			throw new MicrofeedException(SPMicrofeedStatusCode.ServerError_Initialization, ex);
		}
		return null;
	}

	internal static bool SendAtMentionEmail(SPMicrofeedPost post, SPMicrofeedThread thread, Dictionary<string, string> templatizedPostContent, MicroBlogEntity mentionedUser)
	{
		if (MicroBlogEntity.IsNullOrPlaceholder(mentionedUser) || mentionedUser.Email == null || !AreAtMentionEmailsEnabled(mentionedUser.EmailOptIn))
		{
			return true;
		}
		AtMentionEmailOptions atMentionEmailOptions = new AtMentionEmailOptions();
		atMentionEmailOptions.post = post;
		atMentionEmailOptions.thread = thread;
		atMentionEmailOptions.templatizedPostContent = templatizedPostContent;
		atMentionEmailOptions.mentionedUser = mentionedUser;
		if (thread.RootPost.RootPostOwner.EntityType == MicroBlogEntityType.Site)
		{
			Uri entityURI = thread.RootPost.RootPostOwner.EntityURI;
			if (entityURI == null)
			{
				return false;
			}
			atMentionEmailOptions.webUrl = entityURI.ToString();
		}
		return ThreadPool.QueueUserWorkItem(SendAtMentionEmailWorkItem, atMentionEmailOptions);
	}

	internal static bool PostAsyncReferencePost(SPMicrofeedThread thread, SPMicrofeedPostOptions postOptions)
	{
		AsyncReferencePost asyncReferencePost = new AsyncReferencePost();
		asyncReferencePost.Thread = thread;
		asyncReferencePost.PostOptions = postOptions;
		asyncReferencePost.Correlation = ULS.CorrelationGet();
		AsyncReferencePost asyncReferencePost2 = asyncReferencePost;
		if (thread.ThreadOwner.EntityType == MicroBlogEntityType.Site)
		{
			Uri entityURI = thread.RootPost.RootPostOwner.EntityURI;
			if (entityURI == null)
			{
				return false;
			}
			asyncReferencePost2.webUrl = entityURI.ToString();
		}
		bool result = ThreadPool.QueueUserWorkItem(AsyncReferencePostWorkItem, asyncReferencePost2);
		ULS.SendTraceTag(2961746u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MBUtilities.PostAsyncReferencePost({0)}) {1} queued to {2}", asyncReferencePost2.Correlation.ToString(), postOptions.DefinitionName, postOptions.ThreadOwner.AccountName);
		return result;
	}

	private static void AsyncReferencePostWorkItem(object state)
	{
		using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("AsyncReferencePostWorkItem");
		AsyncReferencePost asyncReferencePost = (AsyncReferencePost)state;
		if (asyncReferencePost == null)
		{
			ULS.SendTraceTag(2961747u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "{0} failed, missing thread params", sPMonitoredScope.Name);
			return;
		}
		sPMonitoredScope.Name = sPMonitoredScope.Name + "(" + asyncReferencePost.Correlation.ToString() + ") ";
		SPMicrofeedThread thread = asyncReferencePost.Thread;
		SPMicrofeedPostOptions postOptions = asyncReferencePost.PostOptions;
		string text = asyncReferencePost.webUrl;
		if (postOptions == null || thread == null)
		{
			ULS.SendTraceTag(2961748u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "{0} failed, missing postOptions, thread", sPMonitoredScope.Name);
			return;
		}
		MicroBlogEntity threadOwner = postOptions.ThreadOwner;
		if (MicroBlogEntity.IsNullOrPlaceholder(threadOwner))
		{
			ULS.SendTraceTag(2961749u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "{0} failed, invalid thread owner", sPMonitoredScope.Name);
			return;
		}
		string accountName = threadOwner.AccountName;
		string identifier = thread.Identifier;
		SPServiceContext contextForObject = GetContextForObject(threadOwner, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No);
		if (contextForObject == null)
		{
			ULS.SendTraceTag(2961750u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "{0} failed to get a context to {1} Post {2}", sPMonitoredScope.Name, accountName, identifier);
			return;
		}
		using (new SPServiceContextScope(contextForObject))
		{
			try
			{
				if (string.IsNullOrEmpty(text))
				{
					text = GetMySiteHostWebUrl(contextForObject, postOptions.ThreadOwner.PartitionID);
				}
				using (Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper())
				{
					string name = sPMonitoredScope.Name;
					sPMonitoredScope.Name = name + accountName + "," + text + "," + identifier;
					thread.NewReferenceRootPost(postOptions);
					ULS.SendTraceTag(2961751u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "{0}  Complete", sPMonitoredScope.Name);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2961752u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "{0}  Exception:[{1}]", sPMonitoredScope.Name, ex.ToString());
			}
		}
	}

	private static void SendAtMentionEmailWorkItem(object state)
	{
		AtMentionEmailOptions atMentionEmailOptions = (AtMentionEmailOptions)state;
		if (atMentionEmailOptions == null)
		{
			ULS.SendTraceTag(1577493u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.SendAtMentionEmailWorkItem() failed because options was null. Post id was = {0}", atMentionEmailOptions.post.ID);
			return;
		}
		bool flag = false;
		try
		{
			SPServiceContext contextForObject = GetContextForObject(atMentionEmailOptions.thread.ThreadOwner, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No);
			if (contextForObject == null)
			{
				ULS.SendTraceTag(2373843u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.SendAtMentionEmailWorkItem() failed to get a context. Post id was = {0}", atMentionEmailOptions.post.ID);
				return;
			}
			string text = atMentionEmailOptions.webUrl;
			if (string.IsNullOrEmpty(text))
			{
				text = GetMySiteHostWebUrl(contextForObject, atMentionEmailOptions.post.Author.PartitionID);
			}
			using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
			SPWeb web = sPMicrofeedStoreContextWrapper.Store.WebCache.GetWeb(text, elevated: false);
			flag = SendMicroblogNotificationMailMessage(MicroBlogMailMessageType.AtMention, atMentionEmailOptions.mentionedUser.Email, atMentionEmailOptions.post, atMentionEmailOptions.thread, atMentionEmailOptions.templatizedPostContent, web);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1361602u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.SendAtMentionEmailWorkItem() post id = [{0}] Exception:[{1}]", atMentionEmailOptions.post.ID, ex);
		}
		finally
		{
			if (!flag)
			{
				ULS.SendTraceTag(1061338u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.SendAtMentionEmailWorkItem() Failed. To: {0}", atMentionEmailOptions.mentionedUser.Email);
			}
		}
	}

	internal static bool SendReplyNotificationEmails(SPMicrofeedPost post, SPMicrofeedThread thread, Dictionary<string, string> templatizedPostContent, IEnumerable<MicroBlogEntity> mentionedUsers)
	{
		ReplyNotificationEmailOptions replyNotificationEmailOptions = new ReplyNotificationEmailOptions();
		replyNotificationEmailOptions.post = post;
		replyNotificationEmailOptions.thread = thread;
		replyNotificationEmailOptions.templatizedPostContent = templatizedPostContent;
		replyNotificationEmailOptions.accountsToEmail = thread.RootPost.EMailSubscribers;
		replyNotificationEmailOptions.mentionedUsers = mentionedUsers;
		if (DoesRootPostAuthorWantNotificationEmails(thread.RootPost) && !MicroBlogEntity.IsNullOrPlaceholder(thread.RootPost.Author))
		{
			replyNotificationEmailOptions.rootPostAuthorToEmail = thread.RootPost.Author;
		}
		else
		{
			replyNotificationEmailOptions.rootPostAuthorToEmail = null;
		}
		if (thread.RootPost.RootPostOwner.EntityType == MicroBlogEntityType.Site)
		{
			Uri entityURI = thread.RootPost.RootPostOwner.EntityURI;
			if (entityURI == null)
			{
				return false;
			}
			replyNotificationEmailOptions.webUrl = entityURI.ToString();
		}
		return ThreadPool.QueueUserWorkItem(SendReplyNotificationEmailsWorkItem, replyNotificationEmailOptions);
	}

	internal static bool DoesRootPostAuthorWantNotificationEmails(SPMicrofeedPost threadRootPost)
	{
		MicroBlogEntity author = threadRootPost.Author;
		bool result = false;
		if ((string.IsNullOrEmpty(threadRootPost.EMailUnsubscribed) || !threadRootPost.EMailUnsubscribed.Contains(author.AccountName)) && (string.IsNullOrEmpty(threadRootPost.EMailSubscribers) || !threadRootPost.EMailSubscribers.Contains(author.AccountName) || !AreReplyToMyRepliesEmailsEnabled(author.EmailOptIn)) && !string.IsNullOrEmpty(author.Email) && AreReplyToMeEmailsEnabled(author.EmailOptIn))
		{
			result = true;
		}
		return result;
	}

	private static void SendReplyNotificationEmailsWorkItem(object state)
	{
		ReplyNotificationEmailOptions replyNotificationEmailOptions = (ReplyNotificationEmailOptions)state;
		if (replyNotificationEmailOptions == null)
		{
			ULS.SendTraceTag(1361603u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.SendReplyNotificationEmailsWorkItem() failed because options was null. Post id was = {0}", replyNotificationEmailOptions.post.ID);
			return;
		}
		try
		{
			SPServiceContext contextForObject = GetContextForObject(replyNotificationEmailOptions.thread.ThreadOwner, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No);
			if (contextForObject == null)
			{
				ULS.SendTraceTag(1361604u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.SendReplyNotificationEmailsWorkItem() failed to get a context. Post id was = {0}", replyNotificationEmailOptions.post.ID);
				return;
			}
			string text = replyNotificationEmailOptions.webUrl;
			if (string.IsNullOrEmpty(text))
			{
				text = GetMySiteHostWebUrl(contextForObject, replyNotificationEmailOptions.post.Author.PartitionID);
			}
			using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
			SPWeb web = sPMicrofeedStoreContextWrapper.Store.WebCache.GetWeb(text, elevated: false);
			if (replyNotificationEmailOptions.rootPostAuthorToEmail != null && !replyNotificationEmailOptions.mentionedUsers.Contains(replyNotificationEmailOptions.rootPostAuthorToEmail))
			{
				SendReplyNotificationEmail(replyNotificationEmailOptions, replyNotificationEmailOptions.rootPostAuthorToEmail.Email, web);
			}
			string[] source = replyNotificationEmailOptions.accountsToEmail.Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries);
			UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader(contextForObject).GetUserProfileManager();
			if (userProfileManager == null)
			{
				ULS.SendTraceTag(1361605u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.SendReplyNotificationEmailsWorkItem() failed to get UserProfileManager. Post id was = {0}", replyNotificationEmailOptions.post.ID);
				return;
			}
			List<UserProfile> userProfiles = GetUserProfiles(source.ToList(), contextForObject, userProfileManager);
			foreach (UserProfile item in userProfiles)
			{
				bool flag = false;
				foreach (MicroBlogEntity mentionedUser in replyNotificationEmailOptions.mentionedUsers)
				{
					if (mentionedUser.AccountName == item.AccountName)
					{
						flag = true;
						break;
					}
				}
				if (!flag)
				{
					string text2 = (string)item["WorkEmail"].Value;
					if (!string.IsNullOrEmpty(text2) && AreReplyToMyRepliesEmailsEnabled(item.EmailOptin) && !replyNotificationEmailOptions.post.Author.AccountName.Equals(item.AccountName, StringComparison.InvariantCultureIgnoreCase))
					{
						SendReplyNotificationEmail(replyNotificationEmailOptions, text2, web);
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1361606u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.SendReplyNotificationEmailsWorkItem() post id = [{0}] Exception:[{1}]", replyNotificationEmailOptions.post.ID, ex);
		}
	}

	private static bool SendReplyNotificationEmail(ReplyNotificationEmailOptions options, string toAddress, SPWeb web)
	{
		if (string.IsNullOrEmpty(toAddress))
		{
			return false;
		}
		bool flag = false;
		try
		{
			flag = SendMicroblogNotificationMailMessage(MicroBlogMailMessageType.ReplyToPost, toAddress, options.post, options.thread, options.templatizedPostContent, web);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1361607u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.SendReplyNotificationEmail() post id = [{0}] Exception:[{1}]", options.post.ID, ex);
		}
		finally
		{
			if (!flag)
			{
				ULS.SendTraceTag(1061339u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBUtilities.SendReplyNotificationEmail() Failed. To: {0} ThreadID: '{1}'", toAddress, options.post.ID);
			}
		}
		return flag;
	}

	private static bool SendMicroblogNotificationMailMessage(MicroBlogMailMessageType messageType, string toAddress, SPMicrofeedPost post, SPMicrofeedThread thread, Dictionary<string, string> templatizedPostContent, SPWeb web)
	{
		bool flag = false;
		MailMessage mailMessage = null;
		try
		{
			mailMessage = CreateMicroblogNotificationMailMessage(messageType, toAddress, post, thread, templatizedPostContent, web);
			using SPSmtpClient smtpClient = new SPSmtpClient(web.Site);
			return SPMailMessageHelper.TrySendMailMessage(smtpClient, mailMessage);
		}
		finally
		{
			if (mailMessage != null)
			{
				SPMailMessageHelper.DisposeAttachmentStreams(mailMessage);
				mailMessage.Dispose();
			}
		}
	}

	private static MailMessage CreateMicroblogNotificationMailMessage(MicroBlogMailMessageType messageType, string toAddress, SPMicrofeedPost post, SPMicrofeedThread thread, Dictionary<string, string> templatizedPostContent, SPWeb web)
	{
		using (new SPMonitoredScope("CreateMicroblogNotificationMailMessage (recipient: " + toAddress + ")"))
		{
			CultureInfo emailCultureForRecipient = SPMailMessageHelper.GetEmailCultureForRecipient(web, toAddress);
			bool flag = IsSiteFeedFeatureEnabled(web);
			string microfeedMessageSubject = GetMicrofeedMessageSubject(emailCultureForRecipient, messageType, thread, post, toAddress, web, flag);
			string empty = string.Empty;
			string text = string.Empty;
			string threadUnsubscribeUrl = string.Empty;
			string mobileThreadUrl = string.Empty;
			if (!post.Definition.DefinitionName.Equals("Microsoft.SharePoint.Microfeed.NewDiscussionPost") && !post.Definition.DefinitionName.Equals("Microsoft.SharePoint.Microfeed.NewDiscussionReply") && !post.Definition.DefinitionName.Equals("Microsoft.SharePoint.Microfeed.CommunityBestReply"))
			{
				empty = ((!flag) ? SPMicrofeedManager.CreateStaticThreadLink(web.Url) : (UrlUtility.EnsureTrailingSlash(web.Url) + "newsfeed.aspx"));
				text = empty + "?ThreadID=" + thread.Identifier;
				threadUnsubscribeUrl = text + "&unsubscribe";
				mobileThreadUrl = MobileUrlUtility.GetThreadUrl(thread.Identifier, post.ID, messageType == MicroBlogMailMessageType.AtMention);
			}
			string editProfileUrl = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetEditProfileUrl(GetContextForSite(web.Site), text, "Preferences");
			List<EmbeddedAttachment> list = new List<EmbeddedAttachment>();
			StringBuilder stringBuilder = new StringBuilder();
			AppendMicrofeedThreadHtml(stringBuilder, emailCultureForRecipient, thread, post, templatizedPostContent, text, list, messageType, web, flag);
			AppendMicrofeedThreadLinkHtml(stringBuilder, emailCultureForRecipient, thread, text, mobileThreadUrl, messageType, flag);
			AppendMicrofeedFooterHtml(stringBuilder, emailCultureForRecipient, threadUnsubscribeUrl, editProfileUrl);
			MailMessage socialNotificationMailMessage = SPMailMessageHelper.GetSocialNotificationMailMessage(web, post.Author.Email, post.Author.DisplayName, useSenderAddressAsFromAddress: false, toAddress, emailCultureForRecipient, microfeedMessageSubject, string.Empty, stringBuilder.ToString(), string.Empty, list);
			socialNotificationMailMessage.Headers["Thread-Topic"] = microfeedMessageSubject;
			socialNotificationMailMessage.Headers["Thread-Index"] = ConstructThreadIndexHeader(thread, post);
			SPServiceContext contextForObject = GetContextForObject(thread.ThreadOwner, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No);
			if (contextForObject != null)
			{
				string mySiteEmailSenderName = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(contextForObject).GetMySiteEmailSenderName(post.Author.PartitionID);
				if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.TryCreateMailAddress(mySiteEmailSenderName, out var mailAddress))
				{
					socialNotificationMailMessage.From = mailAddress;
				}
			}
			return socialNotificationMailMessage;
		}
	}

	private static string ConstructThreadIndexHeader(SPMicrofeedThread thread, SPMicrofeedPost post)
	{
		DateTime time = thread.RootPost.Created.AddTicks(1L);
		string text = SPUtility.CreateThreadIndex(null, time);
		string text2 = thread.RootPost.UniqueID.ToString("N");
		checked
		{
			text = text.Remove(text.Length - text2.Length);
			text += text2;
			if (post.UniqueID != thread.RootPost.UniqueID)
			{
				DateTime time2 = post.Created.AddTicks(1L);
				text = SPUtility.CreateThreadIndex(text, time2);
				string text3 = post.UniqueID.ToString("N");
				text = text.Remove(text.Length - 2);
				text += text3.Substring(0, 2);
			}
			return Convert.ToBase64String(SPUtility.HexStringToByteArray(text));
		}
	}

	private static void AppendMicrofeedThreadHtml(StringBuilder htmlBuilder, CultureInfo emailCulture, SPMicrofeedThread thread, SPMicrofeedPost post, Dictionary<string, string> templatizedPostContent, string threadUrl, List<EmbeddedAttachment> embeddedImages, MicroBlogMailMessageType messageType, SPWeb web, bool siteFeedFeatureEnabled)
	{
		htmlBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + "; margin-bottom: 16px;\">", new object[2]
		{
			StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_DefaultFontSize", emailCulture),
			StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_DefaultFontFamily", emailCulture).Replace('"', '\'')
		});
		htmlBuilder.AppendFormat(emailCulture, "<table border=\"0\" cellspacing=\"0\" cellpadding=\"4\" dir=\"{0}\">", new object[1] { SPResource.GetString(emailCulture, "DirectionDirValue") });
		bool flag = messageType == MicroBlogMailMessageType.ReplyToPost && siteFeedFeatureEnabled;
		bool flag2 = messageType == MicroBlogMailMessageType.AtMention && siteFeedFeatureEnabled;
		string empty = string.Empty;
		if (flag)
		{
			empty = string.Format(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_MicroFeedPreviewText_WithSiteName", emailCulture), new object[2]
			{
				post.Author.DisplayName,
				post.RootPostOwner.DisplayName
			});
		}
		else
		{
			string text = (templatizedPostContent.ContainsKey(post.ID) ? templatizedPostContent[post.ID] : post.Content);
			empty = string.Format(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_MicroFeedPreviewText", emailCulture), new object[2]
			{
				post.Author.DisplayName,
				text.Replace("<a ", "<span ").Replace("</a>", "</span>")
			});
		}
		htmlBuilder.AppendFormat(emailCulture, "<tr style=\"height: 0px; display: none;\"><td style=\"font-size: 1px; color: #fff;\" colspan=\"2\">{0}<br/></td></tr>", new object[1] { empty });
		if (flag)
		{
			AppendRefReplyPostTableRowHtml(htmlBuilder, emailCulture, post, embeddedImages);
		}
		checked
		{
			if (flag2)
			{
				string templatizedPostContent2 = (templatizedPostContent.ContainsKey(post.ID) ? templatizedPostContent[post.ID] : post.Content);
				AppendPostTableRowHtml(htmlBuilder, emailCulture, post, templatizedPostContent2, highlightRow: false, embeddedImages, isRootPost: true, web, siteFeedFeatureEnabled);
			}
			else
			{
				string templatizedPostContent3 = (templatizedPostContent.ContainsKey(thread.RootPost.ID) ? templatizedPostContent[thread.RootPost.ID] : thread.RootPost.Content);
				AppendPostTableRowHtml(htmlBuilder, emailCulture, thread.RootPost, templatizedPostContent3, highlightRow: false, embeddedImages, isRootPost: true, web, siteFeedFeatureEnabled);
				if (thread.Replies.Count > 0 && !flag)
				{
					htmlBuilder.AppendFormat(emailCulture, "<tr><td></td><td align=\"{0}\" valign=\"top\">", new object[1] { SPResource.GetString(emailCulture, "AlignLeft") });
					if (thread.ReplyCount > thread.Replies.Count && !string.IsNullOrEmpty(threadUrl))
					{
						AppendMicrofeedViewAllRepliesLinkHtml(htmlBuilder, emailCulture, thread, threadUrl, embeddedImages);
					}
					htmlBuilder.AppendFormat(emailCulture, "<table border=\"0\" cellspacing=\"0\" cellpadding=\"4\" width=\"100%\" dir=\"{0}\">", new object[1] { SPResource.GetString(emailCulture, "DirectionDirValue") });
					for (int num = thread.Replies.Count - 1; num >= 0; num--)
					{
						SPMicrofeedPost sPMicrofeedPost = thread.Replies[num];
						string templatizedPostContent4 = (templatizedPostContent.ContainsKey(sPMicrofeedPost.ID) ? templatizedPostContent[sPMicrofeedPost.ID] : sPMicrofeedPost.Content);
						bool highlightRow = num == 0;
						AppendPostTableRowHtml(htmlBuilder, emailCulture, sPMicrofeedPost, templatizedPostContent4, highlightRow, embeddedImages, isRootPost: false, web, siteFeedFeatureEnabled);
					}
					htmlBuilder.Append("</table>");
					htmlBuilder.Append("</td></tr>");
				}
			}
			htmlBuilder.Append("</table>");
			htmlBuilder.Append("</div>");
		}
	}

	private static void AppendMicrofeedViewAllRepliesLinkHtml(StringBuilder htmlBuilder, CultureInfo emailCulture, SPMicrofeedThread thread, string threadUrl, List<EmbeddedAttachment> embeddedImages)
	{
		htmlBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + "; margin-bottom: 10px;\">", new object[2]
		{
			StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_ViewAllRepliesFontSize", emailCulture),
			StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_ViewAllRepliesFontFamily", emailCulture).Replace('"', '\'')
		});
		string text = "ViewAllRepliesArrow";
		Stream stream = SPMailMessageHelper.AddImageAttachmentFromLayoutsFolder("DownArrowSmall.11x7x32.png", text, embeddedImages);
		if (stream != null)
		{
			htmlBuilder.AppendFormat(emailCulture, "<a href=\"{0}\">", new object[1] { threadUrl });
			htmlBuilder.AppendFormat(emailCulture, "<img src=\"cid:{0}\" width=\"11\" height=\"7\"/>", new object[1] { text });
			htmlBuilder.Append("</a>");
			htmlBuilder.Append("&nbsp;");
		}
		htmlBuilder.AppendFormat(emailCulture, "<a href=\"{0}\">", new object[1] { threadUrl });
		htmlBuilder.Append(SPHttpUtility.HtmlEncode(string.Format(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_MicroFeedSeeAllRepliesText", emailCulture), new object[1] { thread.ReplyCount.ToString(emailCulture) })));
		htmlBuilder.Append("</a>");
		htmlBuilder.Append("</div>");
	}

	private static void AppendRefReplyPostTableRowHtml(StringBuilder htmlBuilder, CultureInfo emailCulture, SPMicrofeedPost post, List<EmbeddedAttachment> embeddedImages)
	{
		htmlBuilder.AppendFormat(emailCulture, "<tr><td align=\"{0}\" width=\"0\" colspan=\"2\">", new object[1] { SPResource.GetString(emailCulture, "AlignLeft") });
		htmlBuilder.AppendFormat(emailCulture, "<table border=\"0\" cellspacing=\"0\" cellpadding=\"4\" dir=\"{0}\">", new object[1] { SPResource.GetString(emailCulture, "DirectionDirValue") });
		htmlBuilder.AppendFormat(emailCulture, "<tr><td align=\"{0}\" valign=\"middle\">", new object[1] { SPResource.GetString(emailCulture, "AlignLeft") });
		string text = "RefReplyPostImage" + post.ID;
		Stream stream = SPMailMessageHelper.AddImageAttachmentFromLayoutsFolder("RepliedTo.11x11x32.png", text, embeddedImages);
		if (stream != null)
		{
			htmlBuilder.AppendFormat(emailCulture, "<img src=\"cid:{0}\" width=\"11\" height=\"11\" />", new object[1] { text });
		}
		htmlBuilder.AppendFormat(emailCulture, "</td><td align=\"{0}\" valign=\"top\">", new object[1] { SPResource.GetString(emailCulture, "AlignLeft") });
		htmlBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + "; white-space:nowrap;\">", new object[2]
		{
			StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_DefaultFontSize", emailCulture),
			StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_DefaultFontFamily", emailCulture).Replace('"', '\'')
		});
		string text2 = string.Format(emailCulture, "<a href=\"{0}\">", new object[1] { post.Author.EntityURI }) + post.Author.DisplayName + "</a>";
		htmlBuilder.AppendFormat(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_MicrofeedReplyToPost_Content", emailCulture), new object[1] { text2 });
		htmlBuilder.Append("</div>");
		htmlBuilder.Append("</td></tr></table>");
		htmlBuilder.Append("</td></tr>");
	}

	private static void AppendPostTableRowHtml(StringBuilder htmlBuilder, CultureInfo emailCulture, SPMicrofeedPost post, string templatizedPostContent, bool highlightRow, List<EmbeddedAttachment> embeddedImages, bool isRootPost, SPWeb web, bool siteFeedFeatureEnabled)
	{
		if (highlightRow)
		{
			htmlBuilder.Append("<tr style=\"background-color: #f1f1f1;\">");
		}
		else
		{
			htmlBuilder.Append("<tr>");
		}
		htmlBuilder.AppendFormat(emailCulture, "<td align=\"{0}\" valign=\"top\" width=\"0\">", new object[1] { SPResource.GetString(emailCulture, "AlignLeft") });
		string text = "PostAuthorImage" + post.ID;
		Stream stream = null;
		stream = ((!(post.Author.PictureURI != null)) ? SPMailMessageHelper.AddImageAttachmentFromLayoutsFolder("person.gif", text, embeddedImages) : SPMailMessageHelper.AddImageAttachmentFromContentDatabase(post.Author.PictureURI.AbsoluteUri, text, embeddedImages));
		if (stream != null)
		{
			htmlBuilder.AppendFormat(emailCulture, "<a href=\"{0}\">", new object[1] { post.Author.EntityURI });
			htmlBuilder.AppendFormat(emailCulture, "<img src=\"cid:{0}\" width=\"48\" />", new object[1] { text });
			htmlBuilder.Append("</a>");
		}
		htmlBuilder.AppendFormat(emailCulture, "</td><td align=\"{0}\" valign=\"top\" width=\"100%\">", new object[1] { SPResource.GetString(emailCulture, "AlignLeft") });
		htmlBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + ";\">", new object[2]
		{
			StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_DefaultFontSize", emailCulture),
			StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_DefaultFontFamily", emailCulture).Replace('"', '\'')
		});
		htmlBuilder.Append("<div>");
		htmlBuilder.AppendFormat(emailCulture, "<a href=\"{0}\">", new object[1] { post.Author.EntityURI });
		htmlBuilder.Append(SPHttpUtility.HtmlEncode(post.Author.DisplayName));
		htmlBuilder.Append("</a>");
		if (isRootPost && siteFeedFeatureEnabled)
		{
			string text2 = UrlUtility.EnsureTrailingSlash(web.Url) + "newsfeed.aspx";
			htmlBuilder.Append("&nbsp;&gt;&nbsp;");
			htmlBuilder.AppendFormat(emailCulture, "<a href=\"{0}\">", new object[1] { text2 });
			htmlBuilder.Append(SPHttpUtility.HtmlEncode(web.Title));
			htmlBuilder.Append("</a>");
		}
		htmlBuilder.Append("</div>");
		htmlBuilder.Append("<div>");
		Regex regex = new Regex("\r?\n");
		htmlBuilder.Append(regex.Replace(templatizedPostContent, "<br/>"));
		htmlBuilder.Append("</div>");
		AppendPostMediaLinkPreviewHtml(htmlBuilder, emailCulture, post, embeddedImages);
		htmlBuilder.Append("</div>");
		htmlBuilder.Append("</td></tr>");
	}

	private static void AppendPostMediaLinkPreviewHtml(StringBuilder htmlBuilder, CultureInfo emailCulture, SPMicrofeedPost post, List<EmbeddedAttachment> embeddedImages)
	{
		if (post.MediaLink == null || !(post.MediaLink.PreviewPictureUrl != null))
		{
			return;
		}
		string absoluteUri = post.MediaLink.PreviewPictureUrl.AbsoluteUri;
		string text = "PostMediaPreview" + post.ID;
		Stream stream = SPMailMessageHelper.AddImageAttachmentFromContentDatabase(absoluteUri, text, embeddedImages);
		if (stream != null)
		{
			htmlBuilder.Append("<div>");
			if (post.MediaLink.Href != null)
			{
				htmlBuilder.AppendFormat(emailCulture, "<a href=\"{0}\">", new object[1] { post.MediaLink.Href.AbsoluteUri });
				htmlBuilder.AppendFormat(emailCulture, "<img src=\"cid:{0}\" />", new object[1] { text });
				htmlBuilder.Append("</a>");
			}
			else
			{
				htmlBuilder.AppendFormat(emailCulture, "<img src=\"cid:{0}\" />", new object[1] { text });
			}
			htmlBuilder.Append("</div>");
		}
	}

	private static void AppendMicrofeedThreadLinkHtml(StringBuilder htmlBuilder, CultureInfo emailCulture, SPMicrofeedThread thread, string threadUrl, string mobileThreadUrl, MicroBlogMailMessageType messageType, bool siteFeedFeatureEnabled)
	{
		if (string.IsNullOrEmpty(threadUrl))
		{
			return;
		}
		htmlBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + "; margin-bottom: 2px;\">", new object[2]
		{
			StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_ThreadLinkFontSize", emailCulture),
			StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_ThreadLinkFontFamily", emailCulture).Replace('"', '\'')
		});
		htmlBuilder.AppendFormat(emailCulture, "<a href=\"{0}\">", new object[1] { threadUrl });
		if (messageType == MicroBlogMailMessageType.ReplyToPost && siteFeedFeatureEnabled)
		{
			if (thread.ReplyCount == 1)
			{
				htmlBuilder.Append(SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo("Email_MicroFeedSeeOneReplyText", emailCulture)));
			}
			else
			{
				htmlBuilder.Append(SPHttpUtility.HtmlEncode(string.Format(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_MicroFeedSeeAllRepliesText", emailCulture), new object[1] { thread.ReplyCount.ToString(emailCulture) })));
			}
		}
		else
		{
			htmlBuilder.Append(SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo("Email_MicroFeedThreadLinkText", emailCulture)));
		}
		htmlBuilder.Append("</a>");
		htmlBuilder.Append("</div>");
		if (!string.IsNullOrEmpty(mobileThreadUrl))
		{
			htmlBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.SubtleTextColor + "; margin-bottom: 16px;\">", new object[2]
			{
				StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_ContentLinkFontSize", emailCulture),
				StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_ContentLinkFontFamily", emailCulture).Replace('"', '\'')
			});
			string text = string.Format(emailCulture, "<a href=\"{0}\">", new object[1] { threadUrl }) + StringResourceManager.GetStringWithCultureInfo("Email_ContentLink_Web", emailCulture) + "</a>";
			string text2 = string.Format(emailCulture, "<a href=\"{0}\">", new object[1] { mobileThreadUrl }) + StringResourceManager.GetStringWithCultureInfo("Email_ContentLink_Mobile", emailCulture) + "</a>";
			htmlBuilder.AppendFormat(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_ContentLink_Format", emailCulture), new object[2] { text, text2 });
			htmlBuilder.Append("</div>");
		}
	}

	private static void AppendMicrofeedFooterHtml(StringBuilder htmlBuilder, CultureInfo emailCulture, string threadUnsubscribeUrl, string emailSettingsUrl)
	{
		if (!string.IsNullOrEmpty(threadUnsubscribeUrl) && !string.IsNullOrEmpty(emailSettingsUrl))
		{
			htmlBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1};\">", new object[2]
			{
				StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_FooterFontSize", emailCulture),
				StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_FooterFontFamily", emailCulture).Replace('"', '\'')
			});
			htmlBuilder.AppendFormat(emailCulture, SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo("Email_MicroFeedReplyUnsubscribeText", emailCulture)), string.Format(emailCulture, "<a href=\"{0}\">", new object[1] { threadUnsubscribeUrl }), "</a>", "<br/>", string.Format(emailCulture, "<a href=\"{0}\">", new object[1] { emailSettingsUrl }), "</a>");
			htmlBuilder.Append("</div>");
		}
	}

	private static string GetMicrofeedMessageSubject(CultureInfo emailCulture, MicroBlogMailMessageType messageType, SPMicrofeedThread thread, SPMicrofeedPost post, string toAddress, SPWeb web, bool siteFeedFeatureEnabled)
	{
		string result = string.Empty;
		switch (messageType)
		{
		case MicroBlogMailMessageType.ReplyToPost:
			result = ((!toAddress.Equals(thread.RootPost.Author.Email, StringComparison.OrdinalIgnoreCase)) ? ((!siteFeedFeatureEnabled) ? string.Format(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_MicroFeedReplyToConversationSubject", emailCulture), new object[1] { thread.RootPost.Author.DisplayName }) : string.Format(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_MicroFeedReplyToConversationSubject_WithSiteName", emailCulture), new object[2]
			{
				thread.RootPost.Author.DisplayName,
				web.Title
			})) : ((!siteFeedFeatureEnabled) ? StringResourceManager.GetStringWithCultureInfo("Email_MicroFeedReplyToRootSubject", emailCulture) : string.Format(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_MicroFeedReplyToRootSubject_WithSiteName", emailCulture), new object[1] { web.Title })));
			break;
		case MicroBlogMailMessageType.AtMention:
			result = ((!siteFeedFeatureEnabled) ? string.Format(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_MicroFeedMentionSubject", emailCulture), new object[1] { post.Author.DisplayName }) : string.Format(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_MicroFeedMentionSubject_WithSiteName", emailCulture), new object[2]
			{
				post.Author.DisplayName,
				web.Title
			}));
			break;
		}
		return result;
	}

	internal static string GetMySiteHostWebUrl(SPServiceContext ctx, Guid partitionID)
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(ctx);
		return proxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, partitionID);
	}

	private static bool IsSiteFeedFeatureEnabled(SPWeb web)
	{
		return web.Features[new Guid("15A572C6-E545-4D32-897A-BAB6F5846E18")] != null;
	}

	private static bool AreAtMentionEmailsEnabled(int optInSetting)
	{
		if ((optInSetting & 8) == 0)
		{
			ULS.SendTraceTag(8754068u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "@mentioned emails are enabled");
			return true;
		}
		return false;
	}

	private static bool AreReplyToMeEmailsEnabled(int optInSetting)
	{
		return (optInSetting & 0x10) == 0;
	}

	private static bool AreReplyToMyRepliesEmailsEnabled(int optInSetting)
	{
		return (optInSetting & 0x20) == 0;
	}

	internal static Microsoft.Office.Server.FeedCache.FeedCacheManager GetFeedCacheForObject(FollowedItem followedContent)
	{
		SPServiceContext contextForSite = GetContextForSite(followedContent.SiteId);
		return new Microsoft.Office.Server.FeedCache.FeedCacheManager(contextForSite);
	}

	internal static Microsoft.Office.Server.FeedCache.FeedCacheManager GetFeedCacheForObject(MicroBlogEntity entity)
	{
		SPServiceContext contextForSite = GetContextForSite(entity.SiteID);
		return new Microsoft.Office.Server.FeedCache.FeedCacheManager(contextForSite);
	}

	internal static Microsoft.Office.Server.FeedCache.FeedCacheManager GetFeedCacheForObject(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		SPServiceContext contextForSite = GetContextForSite(entity.SiteID);
		return new Microsoft.Office.Server.FeedCache.FeedCacheManager(contextForSite);
	}

	internal static SPServiceContext GetContext(SPServiceContext context)
	{
		if (context == null)
		{
			return SPServiceContext.Current;
		}
		return context;
	}

	private static SPServiceContext GetContextForObject(MicroBlogEntity entity, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		SPServiceContext sPServiceContext = GetContextForSite(entity.SiteID, onFail);
		if (sPServiceContext == null)
		{
			sPServiceContext = GetContext(null);
		}
		return sPServiceContext;
	}

	internal static SPServiceContext GetContextForObject(Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		SPServiceContext sPServiceContext = GetContextForSite(storeIdentifier.SiteId, onFail);
		if (sPServiceContext == null)
		{
			sPServiceContext = GetContext(null);
		}
		return sPServiceContext;
	}

	internal static SPServiceContext GetContextForSite(Guid siteId, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		SPServiceContext sPServiceContext = SPServiceContext.Current;
		try
		{
			if (sPServiceContext == null)
			{
				using SPSite site = new SPSite(siteId);
				sPServiceContext = SPServiceContext.GetContext(site);
			}
			if (sPServiceContext == null && onFail == Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.NoServiceContext);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1361608u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogUtilities.GetContextForSite threw exception: {0}", ex);
			if (onFail == Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
			{
				throw;
			}
		}
		return sPServiceContext;
	}

	internal static SPServiceContext GetContextForSite(SPSite contextSite)
	{
		SPServiceContext sPServiceContext = SPServiceContext.Current;
		if (sPServiceContext == null && contextSite != null)
		{
			sPServiceContext = SPServiceContext.GetContext(contextSite);
		}
		return sPServiceContext;
	}

	internal static bool RunningWithinHTTPGetRequestContext()
	{
		HttpContext current = HttpContext.Current;
		if (current != null && current.Request != null && string.Compare(current.Request.HttpMethod, "GET", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return true;
		}
		return false;
	}
}

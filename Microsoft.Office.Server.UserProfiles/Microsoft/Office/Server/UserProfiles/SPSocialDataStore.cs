using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Directory;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal sealed class SPSocialDataStore : IDisposable
{
	private bool m_Disposed;

	private bool m_OwnDisposal;

	private Microsoft.Office.Server.UserProfiles.SPSocialDataStoreQuery m_query;

	private SPSite m_site;

	private SPWeb m_web;

	private SPList m_list;

	private string m_webUrl;

	private string m_scopeName;

	internal SPList List => m_list;

	internal SPWeb Web => m_web;

	internal SPSite Site => m_site;

	internal string WebUrl
	{
		get
		{
			if (string.IsNullOrEmpty(m_webUrl) && Web != null)
			{
				m_webUrl = Web.Url;
			}
			return m_webUrl;
		}
	}

	private static SPMonitoredScope CreateMonitoredScope(string name)
	{
		return new SPMonitoredScope("SPSocialDataStore." + name);
	}

	internal SPList OpenList(string name)
	{
		try
		{
			using (CreateMonitoredScope("OpenList( " + name + " )"))
			{
				string strUrl = UrlUtility.EnsureTrailingSlash(WebUrl) + name;
				return m_web.GetList(strUrl);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1065729u, ULSCat.msoulscat_SPS_UserProfiles, FollowedContent.GetTraceSeverityForException(ex), "SPSocialDataStore.OpenList: List not found: {0}", ex.ToString());
			return null;
		}
	}

	internal void ThrowIfListIsNull()
	{
		if (m_list == null)
		{
			throw new Microsoft.Office.Server.UserProfiles.SocialDataStoreException(SocialDataStoreExceptionCode.SocialListNotFound, SPUtility.GetLocalizedString("$Resources:osrvcore,SocialDataStoreException_SocialListNotFound", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
		}
	}

	internal static bool TryGetForUrl(Uri url, out Microsoft.Office.Server.UserProfiles.SPSocialDataStore dataStore)
	{
		using (new SPMonitoredScope("SPSocialDataStore.TryGetForUrl(" + url.ToString() + ")"))
		{
			SPSite sPSite = null;
			SPWeb sPWeb = null;
			try
			{
				sPSite = new SPSite(url.ToString());
				sPWeb = sPSite.OpenWeb(url.ToString(), requireExactUrl: false);
				if (sPWeb.Exists)
				{
					dataStore = new Microsoft.Office.Server.UserProfiles.SPSocialDataStore(sPWeb, url.ToString(), bOwnDisposal: true);
					return true;
				}
				dataStore = null;
				return false;
			}
			catch (Exception ex)
			{
				if (!(ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException))
				{
					ULS.SendTraceTag(1061347u, ULSCat.msoulscat_SPS_UserProfiles, FollowedContent.GetTraceSeverityForException(ex), "SPSocialDataStore.Constructor: Unexpected exception: {0}", ex.ToString());
				}
				sPSite?.Close();
				sPWeb?.Close();
				dataStore = null;
				return false;
			}
		}
	}

	internal SPSocialDataStore(UserProfile userProfile)
	{
		checked
		{
			try
			{
				if (userProfile == null)
				{
					throw new ArgumentNullException("userProfile");
				}
				m_site = userProfile.PersonalSite;
				if (m_site == null)
				{
					UserProfileManager profileManager = userProfile.ProfileManager;
					if (!profileManager.UserProfileApplicationProxy.CheckUserAccess(profileManager.PartitionID, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseMicrobloggingAndFollowing))
					{
						throw new Microsoft.Office.Server.UserProfiles.SocialDataStoreException(SocialDataStoreExceptionCode.CannotCreatePersonalSite, SPUtility.GetLocalizedString("$Resources:osrvcore,SocialDataStoreException_CannotCreatePersonalSite", null, (uint)CultureInfo.CurrentUICulture.LCID));
					}
					if (!userProfile.PersonalSiteCapabilities.HasFlag(PersonalSiteCapabilities.Social))
					{
						throw new Microsoft.Office.Server.UserProfiles.SocialDataStoreException(SocialDataStoreExceptionCode.NoSocialFeatures, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_NoSocialFeatures", null, (uint)CultureInfo.CurrentUICulture.LCID));
					}
					throw new Microsoft.Office.Server.UserProfiles.SocialDataStoreException(SocialDataStoreExceptionCode.PersonalSiteNotFound, SPUtility.GetLocalizedString("$Resources:osrvcore,SocialDataStoreException_PersonalSiteNotFound", null, (uint)CultureInfo.CurrentUICulture.LCID));
				}
				SPWeb rootWeb = m_site.RootWeb;
				Initialize(rootWeb, userProfile.PersonalUrl.ToString(), bOwnDisposal: true);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1344216u, ULSCat.msoulscat_SPS_UserProfiles, FollowedContent.GetTraceSeverityForException(ex), "SPSocialDataStore.Constructor: Unexpected exception: {0}", ex.ToString());
				throw;
			}
		}
	}

	internal SPSocialDataStore(string url)
	{
		m_site = new SPSite(url);
		if (UrlUtility.EnsureTrailingSlash(m_site.Url).IndexOf(url, StringComparison.OrdinalIgnoreCase) < 0)
		{
			m_site.Close();
			throw new Microsoft.Office.Server.UserProfiles.SocialDataStoreException(SocialDataStoreExceptionCode.PersonalSiteNotFound, SPUtility.GetLocalizedString("$Resources:osrvcore,SocialDataStoreException_PersonalSiteNotFound", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
		}
		SPWeb web = m_site.OpenWeb(url, requireExactUrl: false);
		Initialize(web, url, bOwnDisposal: true);
	}

	internal SPSocialDataStore(SPWeb web, string url = null, bool bOwnDisposal = false)
	{
		m_site = web.Site;
		Initialize(web, url, bOwnDisposal);
	}

	private void Initialize(SPWeb web, string url, bool bOwnDisposal)
	{
		m_webUrl = url;
		m_OwnDisposal = bOwnDisposal;
		m_web = web;
		m_list = OpenList("Social");
		m_query = new Microsoft.Office.Server.UserProfiles.SPSocialDataStoreQuery(m_list);
		m_scopeName = "Private";
	}

	internal static Uri SerializeUrlForStorageAsUri(Uri uri)
	{
		if (uri == null)
		{
			return null;
		}
		string text = SerializeUrlForStorage(uri);
		if (string.IsNullOrEmpty(text))
		{
			return null;
		}
		return new Uri(text);
	}

	internal static string SerializeUrlForStorage(string url)
	{
		if (string.IsNullOrEmpty(url))
		{
			return null;
		}
		return SerializeUrlForStorage(new Uri(url));
	}

	internal static string SerializeUrlForStorage(Uri uri)
	{
		if (uri == null)
		{
			return string.Empty;
		}
		string url = ((!uri.IsAbsoluteUri) ? new Uri(uri.AbsoluteUri).ToString() : uri.ToString());
		return SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(url);
	}

	internal static Uri DeserializeUrlFromStorage(Uri url, SPUrlZone zone)
	{
		if (url == null)
		{
			return null;
		}
		return DeserializeUrlFromStorage(url.ToString(), zone);
	}

	internal static Uri DeserializeUrlFromStorage(string url, SPUrlZone zone)
	{
		if (string.IsNullOrEmpty(url))
		{
			return null;
		}
		string uriString = SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(url, zone);
		return new Uri(uriString);
	}

	private static string SerializeTitleForStorage(SPListItem listItem, string title)
	{
		if (string.IsNullOrEmpty(title))
		{
			return title;
		}
		int num;
		if (!(listItem.Fields.TryGetFieldByStaticName("Title") is SPFieldText sPFieldText))
		{
			num = Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.DefaultMaxTitleLength;
			ULS.SendTraceTag(5269123u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SPSocialDataStore.SerializeTitleForStorage: Social list Title field is not a text field");
		}
		else
		{
			num = sPFieldText.MaxLength;
		}
		if (num <= 0)
		{
			return string.Empty;
		}
		checked
		{
			if (title.Length > num)
			{
				string stringWithCultureInfo = StringResourceManager.GetStringWithCultureInfo("FeedNotifications_Ellipsis", CultureInfo.CurrentUICulture);
				if (num > stringWithCultureInfo.Length)
				{
					return title.Substring(0, num - stringWithCultureInfo.Length) + stringWithCultureInfo;
				}
				return stringWithCultureInfo.Substring(0, stringWithCultureInfo.Length - num);
			}
			return title;
		}
	}

	private string EnsureScopeExists(string scopeName, bool secured)
	{
		using (CreateMonitoredScope("EnsureScopeExists( " + scopeName.ToString() + " )"))
		{
			string url = m_list.RootFolder.Url;
			string text = url + "/" + scopeName;
			SPFolder folder = m_web.GetFolder(text);
			if (!folder.Exists)
			{
				SPListItem sPListItem = m_list.AddItem(url, SPFileSystemObjectType.Folder, scopeName);
				sPListItem["ContentTypeId"] = "0x01200029E1F7200C2F49D9A9C5FA014063F220";
				sPListItem.Update();
				if (secured)
				{
					sPListItem.BreakRoleInheritance(copyRoleAssignments: false, clearSubscopes: true);
				}
			}
			return text;
		}
	}

	private string EnsureNamespaceExists(string ns, string scopeName, bool secured)
	{
		using (CreateMonitoredScope("EnsureNamespaceExists( " + ns + ", " + scopeName.ToString() + " )"))
		{
			string url = m_list.RootFolder.Url;
			string text = url + "/" + scopeName + "/" + ns;
			SPFolder folder = m_web.GetFolder(text);
			if (!folder.Exists)
			{
				string folderUrl = EnsureScopeExists(scopeName, secured);
				SPListItem sPListItem = m_list.AddItem(folderUrl, SPFileSystemObjectType.Folder, ns);
				sPListItem["ContentTypeId"] = "0x0120001F6E5E1DE9E5447195CFF4F4FC5DDF5B";
				sPListItem.Update();
			}
			return text;
		}
	}

	private SPListItem CreateItem(string contentTypeId, string ns, string scopeName, bool secured)
	{
		string folderUrl = EnsureNamespaceExists(ns, scopeName, secured);
		SPListItem sPListItem = m_list.AddItem(folderUrl, SPFileSystemObjectType.File);
		sPListItem["ContentTypeId"] = contentTypeId;
		return sPListItem;
	}

	internal Microsoft.Office.Server.UserProfiles.MicroBlogInfo GetMicroblogInfo()
	{
		ThrowIfListIsNull();
		return GetMicroblogInfoInternal(consolidated: false);
	}

	internal Microsoft.Office.Server.UserProfiles.MicroBlogInfo GetMicroblogConsolidatedInfo()
	{
		ThrowIfListIsNull();
		return GetMicroblogInfoInternal(consolidated: true);
	}

	private Microsoft.Office.Server.UserProfiles.MicroBlogInfo GetMicroblogInfoInternal(bool consolidated)
	{
		using (CreateMonitoredScope("GetMicroblogInfoInternal( " + consolidated + " )"))
		{
			m_query.AddToQuery("0x0100415C46DF0F4B45939BDEC96C5014A10E", Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.MBInfoFields);
			if (consolidated)
			{
				m_query.AddToQuery("0x01FC00", Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.ConsolidatedItemFields);
			}
			SPListItemCollection items = m_query.GetItems();
			Microsoft.Office.Server.UserProfiles.MicroBlogInfo microBlogInfo = new Microsoft.Office.Server.UserProfiles.MicroBlogInfo();
			microBlogInfo.ListId = List.ID;
			foreach (SPListItem item2 in items)
			{
				string text = item2["ContentTypeId"].ToString();
				if (text.StartsWith("0x0100415C46DF0F4B45939BDEC96C5014A10E", StringComparison.OrdinalIgnoreCase))
				{
					microBlogInfo.UnreadMentions = (int)item2["UnreadMentions"];
					if (item2["LastPostId"] != null)
					{
						microBlogInfo.LastPostId = (string)item2["LastPostId"];
					}
					if (item2["SocialProperties"] != null)
					{
						microBlogInfo.SocialProperties = (string)item2["SocialProperties"];
					}
				}
				else if (text.StartsWith("0x01FC00", StringComparison.OrdinalIgnoreCase))
				{
					FollowedItem item = ReadFollowedItem(item2);
					microBlogInfo.AddItem(item);
				}
			}
			return microBlogInfo;
		}
	}

	internal bool HasGroupMembershipChangedAndSyncChanges(IEnumerable<Group> groups)
	{
		ThrowIfListIsNull();
		if (!m_list.Fields.ContainsFieldWithStaticName("GroupId"))
		{
			ULS.SendTraceTag(5009936u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SPSocialDataStore.SyncFollowedGroups: Social list is missing the GroupId field");
			throw new SPException(string.Format(CultureInfo.CurrentCulture, SPResource.GetString(CultureInfo.CurrentCulture, "FieldGoneByName"), new object[1] { SPUtility.GetLocalizedString("$Resources:spscore,ContentFollowingOnet_Fields_GroupIdDisplayName;", null, checked((uint)CultureInfo.CurrentCulture.LCID)) }));
		}
		Microsoft.Office.Server.UserProfiles.SPSocialDataStoreQuery sPSocialDataStoreQuery = new Microsoft.Office.Server.UserProfiles.SPSocialDataStoreQuery(m_list);
		sPSocialDataStoreQuery.AddToQuery("0x01FC00533CDB8F4EAE447D941948EFAE32BFD5", Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.GroupsSyncFields);
		SPListItemCollection items = sPSocialDataStoreQuery.GetItems();
		List<SPListItem> list = new List<SPListItem>();
		bool result = false;
		Dictionary<string, Guid> dictionary = new Dictionary<string, Guid>();
		Dictionary<Guid, Tuple<string, string>> dictionary2 = new Dictionary<Guid, Tuple<string, string>>();
		foreach (Group group in groups)
		{
			string text = string.Empty;
			string item = string.Empty;
			Guid guid = Guid.Empty;
			try
			{
				guid = group.Id;
				text = group.SiteUrl;
				item = group.DisplayName;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(5009937u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SPSocialDataStore.SyncFollowedGroups: failure retrieving group with id: ({0}), url: ({1}), exception: {2}", (guid == Guid.Empty) ? "[unknown]" : guid.ToString(), text ?? "[unknown]", ex.ToString());
			}
			if (!(guid != Guid.Empty))
			{
				continue;
			}
			text = SerializeUrlForStorage(text);
			dictionary2.Add(guid, new Tuple<string, string>(text, item));
			if (!string.IsNullOrEmpty(text))
			{
				if (!dictionary.ContainsKey(text))
				{
					dictionary.Add(text, guid);
					continue;
				}
				ULS.SendTraceTag(5009938u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SPSocialDataStore.SyncFollowedGroups: A pair of groups with the same site url has been found. url: ({0}), id1: ({1}), id2: ({2})", text, guid, dictionary[text]);
			}
		}
		foreach (SPListItem item8 in items)
		{
			if (item8["Url"] != null && dictionary.ContainsKey(item8["Url"].ToString()))
			{
				string key = item8["Url"].ToString();
				Guid guid = dictionary[key];
				Guid groupId = GetGroupId(item8);
				string item2 = dictionary2[guid].Item2;
				bool flag = false;
				if (groupId != guid)
				{
					item8["GroupId"] = guid;
					flag = true;
				}
				if (item2 != null)
				{
					string text2 = SerializeTitleForStorage(item8, item2);
					if (item8["Title"] == null || !string.Equals(text2, item8["Title"].ToString(), StringComparison.OrdinalIgnoreCase))
					{
						item8["Title"] = text2;
						flag = true;
					}
				}
				if (flag)
				{
					item8.Update();
					result = true;
				}
				dictionary.Remove(key);
				dictionary2.Remove(guid);
				continue;
			}
			Guid groupId2 = GetGroupId(item8);
			if (!(Guid.Empty != groupId2))
			{
				continue;
			}
			if (dictionary2.ContainsKey(groupId2))
			{
				string item3 = dictionary2[groupId2].Item1;
				if (!string.IsNullOrEmpty(item3))
				{
					string item4 = dictionary2[groupId2].Item2;
					FollowedItem followedItem = FollowedItem.CreateFollowedGroup(groupId2, item4, DeserializeUrlFromStorage(item3, m_list.ParentWeb.Site.Zone));
					UpdateItemData(followedItem, followedItem, null, forceUpdate: true);
					dictionary.Remove(item3);
				}
				dictionary2.Remove(groupId2);
			}
			else
			{
				list.Add(item8);
			}
		}
		if (list.Count > 0 || dictionary2.Count > 0)
		{
			result = true;
		}
		foreach (SPListItem item9 in list)
		{
			item9.Delete();
		}
		foreach (Guid key2 in dictionary2.Keys)
		{
			string item5 = dictionary2[key2].Item1;
			string item6 = dictionary2[key2].Item2;
			FollowedItem item7 = FollowedItem.CreateFollowedGroup(key2, item6, DeserializeUrlFromStorage(item5, m_list.ParentWeb.Site.Zone));
			Follow(item7, null, checkLimit: false);
		}
		return result;
	}

	private static Guid GetGroupId(SPListItem item)
	{
		Guid result = Guid.Empty;
		if (item.Fields.ContainsFieldWithStaticName("GroupId") && item["GroupId"] != null && Guid.TryParse(item["GroupId"].ToString(), out result))
		{
			return result;
		}
		return Guid.Empty;
	}

	internal FollowedItem[] GetFollowedItems(FollowedContentQueryOptions queryOptions = FollowedContentQueryOptions.DefaultOptions, int subType = -1)
	{
		ThrowIfListIsNull();
		List<FollowedItem> list = new List<FollowedItem>();
		bool flag = (queryOptions & FollowedContentQueryOptions.Documents) == FollowedContentQueryOptions.Documents;
		bool flag2 = (queryOptions & FollowedContentQueryOptions.Sites) == FollowedContentQueryOptions.Sites;
		string contentType;
		if (flag && flag2)
		{
			contentType = "0x01FC00";
		}
		else if (flag)
		{
			contentType = "0x01FC00A1B06EC3D1F64BC6A842CF614178A523";
		}
		else
		{
			if (!flag2)
			{
				throw new ArgumentOutOfRangeException("queryOptions");
			}
			contentType = "0x01FC00533CDB8F4EAE447D941948EFAE32BFD5";
		}
		if (subType != -1 && !flag2)
		{
			throw new FollowedContentException(FollowedContentExceptionCode.InvalidSubtypeValue, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_InvalidSubtypeValue", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
		}
		if ((queryOptions & FollowedContentQueryOptions.Hidden) != FollowedContentQueryOptions.Hidden)
		{
			m_query.AddToQuery(contentType, Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.FollowedItemViewFields, "<Eq><FieldRef Name=\"Hidden\"/><Value Type=\"Boolean\">{0}</Value></Eq>", 0);
		}
		else
		{
			m_query.AddToQuery(contentType, Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.FollowedItemViewFields);
		}
		if (flag2)
		{
			m_query.AddToQuery(contentType, Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.FollowedItemViewFields, "<Or><IsNull><FieldRef Name=\"GroupId\"/></IsNull><Eq><FieldRef Name=\"GroupId\"/><Value Type=\"Guid\">{0}</Value></Eq></Or>", Guid.Empty);
		}
		if ((queryOptions & FollowedContentQueryOptions.NonFeed) != FollowedContentQueryOptions.NonFeed)
		{
			m_query.AddToQuery(contentType, Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.DontCareFields, "<Eq><FieldRef Name=\"HasFeed\"/><Value Type=\"Boolean\">{0}</Value></Eq>", 1);
		}
		if (subType >= 0)
		{
			m_query.AddToQuery(contentType, Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.DontCareFields, "<Eq><FieldRef Name=\"Subtype\"/><Value Type=\"Integer\">{0}</Value></Eq>", subType);
		}
		SPListItemCollection items = m_query.GetItems();
		foreach (SPListItem item in items)
		{
			list.Add(ReadFollowedItem(item));
		}
		return list.ToArray();
	}

	internal FollowedItem[] GetOrderedGroups(int rowLimit)
	{
		ThrowIfListIsNull();
		List<FollowedItem> list = new List<FollowedItem>();
		m_query.AddToQuery("0x01FC00533CDB8F4EAE447D941948EFAE32BFD5", Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.FollowedItemViewFields, "<And><IsNotNull><FieldRef Name=\"GroupId\" /></IsNotNull><Neq><FieldRef Name=\"GroupId\" /><Value Type=\"Guid\">{0}</Value></Neq></And>", Guid.Empty.ToString("B"));
		m_query.AddOrderBy("Pinned", ascending: false);
		m_query.AddOrderBy("Created", ascending: false);
		m_query.RowLimit = rowLimit;
		SPListItemCollection items = m_query.GetItems();
		foreach (SPListItem item in items)
		{
			list.Add(ReadFollowedItem(item));
		}
		return list.ToArray();
	}

	internal bool IsFollowed(FollowedItem item)
	{
		ThrowIfListIsNull();
		return GetItem(item) != null;
	}

	internal bool IsFollowedWithLimit(FollowedItem item, out int currentCount)
	{
		ThrowIfListIsNull();
		currentCount = 0;
		string itemNamespace = GetItemNamespace(item.ItemType);
		BuildSingleFollowedItemQuery(item, Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.ConsolidatedItemFields);
		m_query.AddToQuery("0x0120001F6E5E1DE9E5447195CFF4F4FC5DDF5B", Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.ItemCountFields, "<Eq><FieldRef Name=\"Title\"/><Value Type=\"Text\">{0}</Value></Eq>", itemNamespace);
		m_query.RecursiveAll = true;
		SPListItemCollection items = m_query.GetItems();
		SPListItem sPListItem = null;
		foreach (SPListItem item2 in items)
		{
			string text = item2["ContentTypeId"].ToString();
			if (text.StartsWith("0x0120001F6E5E1DE9E5447195CFF4F4FC5DDF5B", StringComparison.OrdinalIgnoreCase))
			{
				if (!int.TryParse(item2["ItemChildCount"].ToString(), out currentCount))
				{
					throw new ArgumentOutOfRangeException("ItemChildCount");
				}
			}
			else
			{
				sPListItem = item2;
			}
		}
		return sPListItem != null;
	}

	internal int GetFollowCount(FollowedItemType type)
	{
		ThrowIfListIsNull();
		string itemNamespace = GetItemNamespace(type);
		m_query.AddToQuery("0x0120001F6E5E1DE9E5447195CFF4F4FC5DDF5B", Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.ItemCountFields, "<Eq><FieldRef Name=\"Title\"/><Value Type=\"Text\">{0}</Value></Eq>", itemNamespace);
		m_query.RecursiveAll = true;
		SPListItem singleResult = m_query.GetSingleResult();
		if (singleResult != null)
		{
			return int.Parse(singleResult["ItemChildCount"].ToString());
		}
		return 0;
	}

	internal bool Load(FollowedItem item)
	{
		ThrowIfListIsNull();
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		SPListItem fullItem = GetFullItem(item, viewFieldsOnly: false);
		if (fullItem != null)
		{
			ReadFollowedItem(fullItem, item);
			return true;
		}
		return false;
	}

	private void BuildSingleFollowedItemQuery(FollowedItem item, string[] fields)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (item.ItemType == FollowedItemType.Unknown || item.ItemType == FollowedItemType.All)
		{
			m_query.AddToQuery("0x01FC00", fields, "<Eq><FieldRef Name=\"Url\"/><Value Type=\"Text\">{0}</Value></Eq>", SerializeUrlForStorage(item.Url));
		}
		else if (item.ItemType == FollowedItemType.Site)
		{
			string text = SerializeUrlForStorage(item.Url);
			if (Guid.Empty != item.GroupId && m_list.Fields.ContainsFieldWithStaticName("GroupId"))
			{
				if (string.IsNullOrEmpty(text))
				{
					m_query.AddToQuery("0x01FC00533CDB8F4EAE447D941948EFAE32BFD5", fields, "<Eq><FieldRef Name=\"GroupId\"/><Value Type=\"Guid\">{0}</Value></Eq>", item.GroupId);
				}
				else
				{
					m_query.AddToQuery("0x01FC00533CDB8F4EAE447D941948EFAE32BFD5", fields, "<Or><Eq><FieldRef Name=\"GroupId\"/><Value Type=\"Guid\">{0}</Value></Eq><Eq><FieldRef Name=\"Url\"/><Value Type=\"Text\">{1}</Value></Eq></Or>", item.GroupId, text);
				}
			}
			else
			{
				m_query.AddToQuery("0x01FC00533CDB8F4EAE447D941948EFAE32BFD5", fields, "<Eq><FieldRef Name=\"Url\"/><Value Type=\"Text\">{0}</Value></Eq>", text);
			}
		}
		else
		{
			if (item.ItemType != FollowedItemType.Document)
			{
				throw new FollowedContentException(FollowedContentExceptionCode.UnsupportedItemType, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_UnsupportedItemType", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
			}
			m_query.AddToQuery("0x01FC00A1B06EC3D1F64BC6A842CF614178A523", fields, "<And><Eq><FieldRef Name=\"ListId\"/><Value Type=\"Guid\">{0}</Value></Eq><Eq><FieldRef Name=\"ItemId\"/><Value Type=\"Integer\">{1}</Value></Eq></And>", item.ListId, item.ItemId);
		}
	}

	private SPListItem GetItem(FollowedItem item, bool viewFieldsOnly = true)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		m_query.ViewFieldsOnly = viewFieldsOnly;
		BuildSingleFollowedItemQuery(item, Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.ConsolidatedItemFields);
		return m_query.GetSingleResult();
	}

	private SPListItem GetFullItem(FollowedItem item, bool viewFieldsOnly = true)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		m_query.ViewFieldsOnly = viewFieldsOnly;
		BuildSingleFollowedItemQuery(item, Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.FollowedItemViewFields);
		return m_query.GetSingleResult();
	}

	internal FollowResultType Follow(FollowedItem item, FollowedItemData data, bool checkLimit = true)
	{
		ThrowIfListIsNull();
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (item.ItemType == FollowedItemType.Unknown)
		{
			return FollowResultType.Failed;
		}
		if (IsFollowedWithLimit(item, out var currentCount))
		{
			m_query.Reset();
			UpdateItemData(item, item, new FollowedItemData(item.Data), forceUpdate: true);
			return FollowResultType.Refollowed;
		}
		if (checkLimit)
		{
			int followLimit = GetFollowLimit(item.ItemType);
			if (currentCount >= followLimit)
			{
				return FollowResultType.HitFollowLimit;
			}
		}
		WriteFollowedItem(item, data);
		return FollowResultType.Followed;
	}

	internal void Unfollow(FollowedItem item)
	{
		ThrowIfListIsNull();
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		SPListItem fullItem = GetFullItem(item, viewFieldsOnly: false);
		if (fullItem == null)
		{
			throw new FollowedContentException(FollowedContentExceptionCode.ItemDoesNotExist, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_ItemDoesNotExist", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
		}
		ReadFollowedItem(fullItem, item);
		item.Hidden = true;
		fullItem.Delete();
	}

	internal void UpdateItemData(FollowedItem item, FollowedItem itemUpdated, FollowedItemData data, bool forceUpdate = false)
	{
		using (CreateMonitoredScope("UpdateItemData()"))
		{
			if (item == null)
			{
				throw new ArgumentNullException("item");
			}
			if (itemUpdated == null)
			{
				throw new ArgumentNullException("itemUpdated");
			}
			SPListItem fullItem = GetFullItem(item, viewFieldsOnly: false);
			if (fullItem == null)
			{
				throw new FollowedContentException(FollowedContentExceptionCode.ItemDoesNotExist, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_ItemDoesNotExist", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
			}
			bool flag = false;
			flag = UpdateItemFieldsIfNecessary(item, itemUpdated, fullItem) || flag;
			flag = UpdatePropertyBag(data, fullItem) || flag;
			if (forceUpdate || flag)
			{
				fullItem.Update();
				ReadFollowedItem(fullItem, itemUpdated);
			}
		}
	}

	private static bool UpdateItemFieldsIfNecessary(FollowedItem item, FollowedItem itemUpdated, SPListItem listItem)
	{
		bool flag = false;
		flag = UpdateItemFieldIfNecessary(SerializeTitleForStorage(listItem, itemUpdated.Title), listItem, "Title") || flag;
		flag = UpdateItemFieldIfNecessary(SerializeUrlForStorage(itemUpdated.Url), listItem, "Url") || flag;
		flag = UpdateItemFieldIfNecessary(SerializeUrlForStorage(itemUpdated.IconUrl), listItem, "IconUrl") || flag;
		flag = UpdateItemFieldIfNecessary(itemUpdated.FileTypeProgid, listItem, "FileTypeProgid") || flag;
		flag = UpdateItemFieldIfNecessary(itemUpdated.ServerUrlProgid, listItem, "ServerUrlProgid") || flag;
		if (listItem.Fields.ContainsFieldWithStaticName("GroupId") && GetGroupId(listItem) != itemUpdated.GroupId)
		{
			listItem["GroupId"] = itemUpdated.GroupId;
			flag = true;
		}
		if (itemUpdated.Pinned >= 0 && listItem.Fields.ContainsFieldWithStaticName("Pinned"))
		{
			if (listItem["Pinned"] == null && itemUpdated.Pinned > 0)
			{
				listItem["Pinned"] = itemUpdated.Pinned;
				flag = true;
			}
			else if (listItem["Pinned"] != null && itemUpdated.Pinned != (int)listItem["Pinned"])
			{
				if (itemUpdated.Pinned == 0)
				{
					listItem["Pinned"] = null;
				}
				else
				{
					listItem["Pinned"] = itemUpdated.Pinned;
				}
				flag = true;
			}
		}
		if (listItem["HasFeed"] == null || itemUpdated.HasFeed != (bool)listItem["HasFeed"])
		{
			listItem["HasFeed"] = itemUpdated.HasFeed;
			flag = true;
		}
		return flag;
	}

	private static bool UpdateItemFieldIfNecessary(string itemUpdatedField, SPListItem listItem, string fieldName)
	{
		if (!string.Equals(itemUpdatedField, (listItem[fieldName] == null) ? null : listItem[fieldName].ToString(), StringComparison.OrdinalIgnoreCase))
		{
			listItem[fieldName] = itemUpdatedField;
			return true;
		}
		return false;
	}

	private static bool UpdatePropertyBag(FollowedItemData data, SPListItem listItem)
	{
		bool result = false;
		if (data != null && data.Properties != null)
		{
			foreach (string key in data.Properties.Keys)
			{
				if (listItem.Properties.ContainsKey(key))
				{
					if (listItem.Properties[key] != data.Properties[key])
					{
						listItem.Properties[key] = data.Properties[key];
						result = true;
					}
				}
				else
				{
					listItem.Properties.Add(key, data.Properties[key]);
					result = true;
				}
			}
		}
		return result;
	}

	internal int ResetUnreadMentions()
	{
		ThrowIfListIsNull();
		using (CreateMonitoredScope("ResetUnreadMentions()"))
		{
			m_query.ViewFieldsOnly = false;
			m_query.AddToQuery("0x0100415C46DF0F4B45939BDEC96C5014A10E", Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.MBInfoFields);
			SPListItem singleResult = m_query.GetSingleResult();
			if (singleResult != null)
			{
				singleResult["UnreadMentions"] = 0;
				singleResult.Update();
			}
			return 0;
		}
	}

	internal int IncrementUnreadMentions()
	{
		ThrowIfListIsNull();
		checked
		{
			using (CreateMonitoredScope("IncrementUnreadMentions()"))
			{
				m_query.ViewFieldsOnly = false;
				m_query.AddToQuery("0x0100415C46DF0F4B45939BDEC96C5014A10E", Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.MBInfoFields);
				int num = 0;
				do
				{
					try
					{
						num++;
						SPListItem sPListItem = m_query.GetSingleResult();
						if (sPListItem == null)
						{
							sPListItem = CreateItem("0x0100415C46DF0F4B45939BDEC96C5014A10E", "Microblogging", m_scopeName, secured: true);
							sPListItem["ContentTypeId"] = "0x0100415C46DF0F4B45939BDEC96C5014A10E";
							sPListItem["UnreadMentions"] = 1;
						}
						else
						{
							sPListItem["UnreadMentions"] = Math.Max(0, (int)sPListItem["UnreadMentions"]) + 1;
						}
						sPListItem.Update();
						return (int)sPListItem["UnreadMentions"];
					}
					catch (Exception ex)
					{
						if (num >= Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxUpdateRetryAttempts)
						{
							ULS.SendTraceTag(2961754u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialDataStore.IncrementUnreadMentions, Save Conflict Exception {0}", ex.ToString());
							throw;
						}
						ULS.SendTraceTag(2961755u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPSocialDataStore.IncrementUnreadMentions, Retry Attempt :{0} / {1}, Exception: {2}", num, Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxUpdateRetryAttempts, ex.ToString());
					}
				}
				while (num < Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxUpdateRetryAttempts);
				return 0;
			}
		}
	}

	internal void SetLastPostId(string postId)
	{
		ThrowIfListIsNull();
		using (CreateMonitoredScope("SetLastPostId()"))
		{
			m_query.ViewFieldsOnly = false;
			m_query.AddToQuery("0x0100415C46DF0F4B45939BDEC96C5014A10E", Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.MBInfoFields);
			SPListItem sPListItem = m_query.GetSingleResult();
			if (sPListItem == null)
			{
				sPListItem = CreateItem("0x0100415C46DF0F4B45939BDEC96C5014A10E", "Microblogging", m_scopeName, secured: true);
				sPListItem["ContentTypeId"] = "0x0100415C46DF0F4B45939BDEC96C5014A10E";
				sPListItem["UnreadMentions"] = 0;
				sPListItem["LastPostId"] = postId;
			}
			else
			{
				sPListItem["LastPostId"] = postId;
			}
			sPListItem.Update();
		}
	}

	internal void SetSocialProperties(string socialProperties)
	{
		ThrowIfListIsNull();
		using (CreateMonitoredScope("SetSocialProperties()"))
		{
			m_query.ViewFieldsOnly = false;
			m_query.AddToQuery("0x0100415C46DF0F4B45939BDEC96C5014A10E", Microsoft.Office.Server.UserProfiles.SocialDataStoreConstants.MBInfoFields);
			SPListItem sPListItem = m_query.GetSingleResult();
			if (sPListItem == null)
			{
				sPListItem = CreateItem("0x0100415C46DF0F4B45939BDEC96C5014A10E", "Microblogging", m_scopeName, secured: true);
				sPListItem["ContentTypeId"] = "0x0100415C46DF0F4B45939BDEC96C5014A10E";
				sPListItem["UnreadMentions"] = 0;
				sPListItem["SocialProperties"] = socialProperties;
			}
			else
			{
				sPListItem["SocialProperties"] = socialProperties;
			}
			sPListItem.Update();
		}
	}

	private void WriteFollowedItem(FollowedItem item, FollowedItemData data = null)
	{
		using (CreateMonitoredScope("WriteFollowedItem()"))
		{
			if (item == null)
			{
				throw new ArgumentNullException("item");
			}
			string itemContentType = GetItemContentType(item.ItemType, throwOnUnknown: true);
			string itemNamespace = GetItemNamespace(item.ItemType);
			SPListItem sPListItem = CreateItem(itemContentType, itemNamespace, m_scopeName, secured: true);
			sPListItem["Title"] = SerializeTitleForStorage(sPListItem, item.Title);
			sPListItem["SiteId"] = item.SiteId;
			sPListItem["WebId"] = item.WebId;
			sPListItem["ListId"] = item.ListId;
			sPListItem["ItemUniqueId"] = item.UniqueId;
			sPListItem["ItemId"] = item.ItemId;
			sPListItem["ContentTypeId"] = itemContentType;
			sPListItem["Subtype"] = item.Subtype;
			sPListItem["File_x0020_Type"] = item.FileType;
			sPListItem["Hidden"] = item.Hidden;
			sPListItem["HasFeed"] = item.HasFeed;
			sPListItem["Flags"] = item.Flags;
			if (m_list.Fields.ContainsFieldWithStaticName("GroupId"))
			{
				sPListItem["GroupId"] = item.GroupId;
			}
			if (m_list.Fields.ContainsFieldWithStaticName("Pinned") && item.Pinned >= 0)
			{
				if (item.Pinned == 0)
				{
					sPListItem["Pinned"] = null;
				}
				else
				{
					sPListItem["Pinned"] = item.Pinned;
				}
			}
			if (item.Url != null)
			{
				sPListItem["Url"] = SerializeUrlForStorage(item.Url);
			}
			if (item.ParentUrl != null)
			{
				sPListItem["ParentUrl"] = SerializeUrlForStorage(item.ParentUrl);
			}
			if (item.IconUrl != null)
			{
				sPListItem["IconUrl"] = SerializeUrlForStorage(item.IconUrl);
			}
			if (item.ItemType == FollowedItemType.Document)
			{
				sPListItem["FileTypeProgid"] = item.FileTypeProgid;
				sPListItem["ServerUrlProgid"] = item.ServerUrlProgid;
			}
			if (data != null)
			{
				foreach (string key in data.Properties.Keys)
				{
					sPListItem.Properties.Add(key, data.Properties[key]);
				}
			}
			sPListItem.Update();
		}
	}

	internal FollowedItem ReadFollowedItem(SPListItem item)
	{
		FollowedItem followedItem = new FollowedItem();
		ReadFollowedItem(item, followedItem);
		return followedItem;
	}

	internal void ReadFollowedItem(SPListItem item, FollowedItem followedItem)
	{
		ReadFollowedItem(item, m_query.Fields, followedItem);
	}

	internal static void ReadFollowedItem(SPListItem item, IEnumerable<string> queryFields, FollowedItem followedItem)
	{
		SPUrlZone zone = item.ParentList.ParentWeb.Site.Zone;
		foreach (string queryField in queryFields)
		{
			if (!item.Fields.ContainsFieldWithStaticName(queryField) || item[queryField] == null)
			{
				continue;
			}
			switch (queryField)
			{
			case "Title":
				followedItem.Title = item[queryField].ToString();
				break;
			case "Url":
				followedItem.Url = DeserializeUrlFromStorage(item[queryField].ToString(), zone);
				break;
			case "ParentUrl":
				followedItem.ParentUrl = DeserializeUrlFromStorage(item[queryField].ToString(), zone);
				break;
			case "IconUrl":
				followedItem.IconUrl = DeserializeUrlFromStorage(item[queryField].ToString(), zone);
				break;
			case "SiteId":
				followedItem.SiteId = new Guid(item[queryField].ToString());
				break;
			case "WebId":
				followedItem.WebId = new Guid(item[queryField].ToString());
				break;
			case "ListId":
				followedItem.ListId = new Guid(item[queryField].ToString());
				break;
			case "ItemId":
				followedItem.ItemId = (int)item[queryField];
				break;
			case "ItemUniqueId":
				followedItem.UniqueId = new Guid(item[queryField].ToString());
				break;
			case "Hidden":
				followedItem.Hidden = (bool)item[queryField];
				break;
			case "HasFeed":
				followedItem.HasFeed = (bool)item[queryField];
				break;
			case "Flags":
				followedItem.Flags = item[queryField].ToString();
				break;
			case "ContentTypeId":
				followedItem.ItemType = GetItemType(item[queryField].ToString());
				break;
			case "Subtype":
				followedItem.Subtype = (int)item[queryField];
				break;
			case "File_x0020_Type":
				followedItem.FileType = item[queryField].ToString();
				break;
			case "FileTypeProgid":
				followedItem.FileTypeProgid = item[queryField].ToString();
				break;
			case "ServerUrlProgid":
				followedItem.ServerUrlProgid = item[queryField].ToString();
				break;
			case "GroupId":
			{
				followedItem.GroupId = Guid.Empty;
				if (Guid.TryParse(item[queryField].ToString(), out var result))
				{
					followedItem.GroupId = result;
				}
				break;
			}
			case "Pinned":
				followedItem.Pinned = (int)item[queryField];
				break;
			case "MetaInfo":
				followedItem.Data = new Dictionary<string, object>();
				foreach (DictionaryEntry property in item.Properties)
				{
					followedItem.Data.Add((string)property.Key, property.Value);
				}
				break;
			}
		}
	}

	private static FollowedItemType GetItemType(string contentType)
	{
		if (contentType.StartsWith("0x01FC00A1B06EC3D1F64BC6A842CF614178A523", StringComparison.OrdinalIgnoreCase))
		{
			return FollowedItemType.Document;
		}
		if (contentType.StartsWith("0x01FC00533CDB8F4EAE447D941948EFAE32BFD5", StringComparison.OrdinalIgnoreCase))
		{
			return FollowedItemType.Site;
		}
		return FollowedItemType.Unknown;
	}

	private static string GetItemNamespace(FollowedItemType type)
	{
		return type switch
		{
			FollowedItemType.Document => "FollowedDocuments", 
			FollowedItemType.Site => "FollowedSites", 
			_ => throw new FollowedContentException(FollowedContentExceptionCode.UnsupportedItemType, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_UnsupportedItemType", null, checked((uint)CultureInfo.CurrentUICulture.LCID))), 
		};
	}

	private static string GetItemContentType(FollowedItemType type, bool throwOnUnknown)
	{
		checked
		{
			switch (type)
			{
			case FollowedItemType.Site:
				return "0x01FC00533CDB8F4EAE447D941948EFAE32BFD5";
			case FollowedItemType.Document:
				return "0x01FC00A1B06EC3D1F64BC6A842CF614178A523";
			case FollowedItemType.Unknown:
				if (throwOnUnknown)
				{
					throw new FollowedContentException(FollowedContentExceptionCode.UnsupportedItemType, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_UnsupportedItemType", null, (uint)CultureInfo.CurrentUICulture.LCID));
				}
				return "0x01FC00";
			default:
				throw new FollowedContentException(FollowedContentExceptionCode.UnsupportedItemType, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_UnsupportedItemType", null, (uint)CultureInfo.CurrentUICulture.LCID));
			}
		}
	}

	private int GetFollowLimit(FollowedItemType type)
	{
		SPServiceContext sPServiceContext = SPServiceContext.Current;
		if (sPServiceContext == null && m_site != null)
		{
			sPServiceContext = SPServiceContext.GetContext(m_site);
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(sPServiceContext);
		return type switch
		{
			FollowedItemType.Document => proxy.DocumentsFollowingLimit, 
			FollowedItemType.Site => proxy.SitesFollowingLimit, 
			_ => -1, 
		};
	}

	internal void OnDisposing()
	{
		if (m_OwnDisposal)
		{
			if (m_web != null)
			{
				m_web.Close();
			}
			if (m_site != null)
			{
				m_site.Close();
			}
		}
		m_Disposed = true;
	}

	public void Dispose()
	{
		Dispose(disposing: true);
	}

	internal void Dispose(bool disposing)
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

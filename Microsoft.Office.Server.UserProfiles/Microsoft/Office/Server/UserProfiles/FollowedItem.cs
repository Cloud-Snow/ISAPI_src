using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.Social;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "EE324D8C-2232-4163-BBA5-38138A571CA7", ValueObject = true)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class FollowedItem
{
	private const string QueryStringParam_ListId = "listId";

	private const string QueryStringParam_ItemId = "itemId";

	private const int MySiteHostWebTemplateID = 54;

	private const int MySitePersonalSiteWebTemplateID = 21;

	private static readonly Guid GroupFeatureId = new Guid("25C934E9-FAF5-49FD-9BB5-4EEB1571EF64");

	[ClientCallableProperty]
	public Uri Url { get; set; }

	[ClientCallableProperty]
	public string Title { get; set; }

	[ClientCallableProperty]
	public IDictionary<string, object> Data { get; set; }

	[ClientCallableProperty]
	public Guid SiteId { get; set; }

	[ClientCallableProperty]
	public Guid WebId { get; set; }

	[ClientCallableProperty]
	public Guid ListId { get; set; }

	[ClientCallableProperty]
	public Guid UniqueId { get; set; }

	[ClientCallableProperty]
	public int ItemId { get; set; }

	[ClientCallableProperty]
	public int Subtype { get; set; }

	[ClientCallableProperty]
	public Uri ParentUrl { get; set; }

	[ClientCallableProperty]
	public Uri IconUrl { get; set; }

	[ClientCallableProperty]
	public bool Hidden { get; set; }

	[ClientCallableProperty]
	public bool HasFeed { get; set; }

	[ClientCallableProperty]
	public string Flags { get; set; }

	[ClientCallableProperty]
	public string FileType { get; set; }

	[ClientCallableProperty]
	public FollowedItemType ItemType { get; set; }

	[ClientCallableProperty]
	public string FileTypeProgid { get; set; }

	[ClientCallableProperty]
	public string ServerUrlProgid { get; set; }

	[ClientCallableProperty]
	public Guid GroupId { get; set; }

	[ClientCallableProperty]
	public int Pinned { get; set; }

	internal bool IsHybrid { get; set; }

	internal FollowedItem(Uri url)
		: this()
	{
		try
		{
			if (url == null)
			{
				throw new ArgumentNullException("url");
			}
			if (string.IsNullOrEmpty(url.Query))
			{
				Url = Microsoft.Office.Server.UserProfiles.SPSocialDataStore.SerializeUrlForStorageAsUri(url);
				ItemType = FollowedItemType.Unknown;
				return;
			}
			ListId = new Guid(HttpUtility.ParseQueryString(url.Query)["listId"]);
			ItemId = int.Parse(HttpUtility.ParseQueryString(url.Query)["itemId"], CultureInfo.InvariantCulture);
			ItemType = FollowedItemType.Document;
			Url = Microsoft.Office.Server.UserProfiles.SPSocialDataStore.SerializeUrlForStorageAsUri(url);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1344212u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Unexpected, "FollowedItem.FollowedItem: Invalid query string on url: {0} Exception: {1}", (url == null) ? string.Empty : url.ToString(), ex.ToString());
			throw new FollowedContentException(FollowedContentExceptionCode.InvalidQueryString, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_InvalidQueryString", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
		}
	}

	public FollowedItem()
	{
		Title = string.Empty;
		ItemId = -1;
		ItemType = FollowedItemType.Unknown;
		Subtype = -1;
		Hidden = false;
		HasFeed = false;
		GroupId = Guid.Empty;
		Pinned = -1;
		IsHybrid = false;
		Data = new Dictionary<string, object>();
	}

	internal static Microsoft.SharePoint.Client.UserProfiles.FollowedItem ToClient(FollowedItem item)
	{
		Microsoft.SharePoint.Client.UserProfiles.FollowedItem followedItem = new Microsoft.SharePoint.Client.UserProfiles.FollowedItem();
		followedItem.Title = item.Title;
		followedItem.SiteId = item.SiteId;
		followedItem.WebId = item.WebId;
		followedItem.ListId = item.ListId;
		followedItem.ItemId = item.ItemId;
		followedItem.UniqueId = item.UniqueId;
		followedItem.Url = item.Url.ToString();
		followedItem.ItemType = (Microsoft.SharePoint.Client.UserProfiles.FollowedItemType)item.ItemType;
		followedItem.Subtype = item.Subtype;
		followedItem.Hidden = item.Hidden;
		followedItem.HasFeed = item.HasFeed;
		followedItem.Flags = item.Flags;
		followedItem.FileType = item.FileType;
		followedItem.FileTypeProgid = item.FileTypeProgid;
		followedItem.ServerUrlProgid = item.ServerUrlProgid;
		followedItem.GroupId = item.GroupId;
		followedItem.Pinned = item.Pinned;
		if (item.IconUrl != null)
		{
			followedItem.IconUrl = item.IconUrl.ToString();
		}
		if (item.ParentUrl != null)
		{
			followedItem.ParentUrl = item.ParentUrl.ToString();
		}
		followedItem.Data = item.Data;
		return followedItem;
	}

	internal static FollowedItem ToServer(Microsoft.SharePoint.Client.UserProfiles.FollowedItem item)
	{
		FollowedItem followedItem = new FollowedItem();
		followedItem.Title = item.Title;
		followedItem.SiteId = item.SiteId;
		followedItem.WebId = item.WebId;
		followedItem.ListId = item.ListId;
		followedItem.ItemId = item.ItemId;
		followedItem.UniqueId = item.UniqueId;
		followedItem.Url = new Uri(item.Url);
		followedItem.ItemType = (FollowedItemType)item.ItemType;
		followedItem.Subtype = item.Subtype;
		followedItem.Hidden = item.Hidden;
		followedItem.HasFeed = item.HasFeed;
		followedItem.Flags = item.Flags;
		followedItem.FileType = item.FileType;
		followedItem.FileTypeProgid = item.FileTypeProgid;
		followedItem.ServerUrlProgid = item.ServerUrlProgid;
		followedItem.GroupId = item.GroupId;
		followedItem.Pinned = item.Pinned;
		if (item.IconUrl != null)
		{
			followedItem.IconUrl = new Uri(item.IconUrl);
		}
		if (item.ParentUrl != null)
		{
			followedItem.ParentUrl = new Uri(item.ParentUrl);
		}
		followedItem.Data = (Dictionary<string, object>)item.Data;
		return followedItem;
	}

	private static Guid GetGroupIdFromWeb(SPWeb web)
	{
		Guid result = Guid.Empty;
		if (web.Features[GroupFeatureId] != null)
		{
			object obj = web.AllProperties["GroupId"];
			if (obj != null && !Guid.TryParse(web.AllProperties["GroupId"].ToString(), out result))
			{
				result = Guid.Empty;
			}
		}
		return result;
	}

	private static FollowedItem CreateFollowedDocument(SPListItem doc, FollowedItemData data)
	{
		if (doc != null)
		{
			_ = doc.ContentTypeId;
			if (!doc.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.Document))
			{
				string errorMessage = checked(doc.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.Folder) ? SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_UnsupportedItemTypeFolder", null, (uint)CultureInfo.CurrentUICulture.LCID) : SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_UnsupportedItemType", null, (uint)CultureInfo.CurrentUICulture.LCID));
				ULS.SendTraceTag(1344213u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.High, "FollowedContent.CreateFollowedDocument: Unsupported item type");
				throw new FollowedContentException(FollowedContentExceptionCode.UnsupportedItemType, errorMessage);
			}
			FollowedItem followedItem = new FollowedItem();
			followedItem.SiteId = doc.Web.Site.ID;
			followedItem.WebId = doc.Web.ID;
			followedItem.ListId = doc.ParentList.ID;
			followedItem.UniqueId = doc.UniqueId;
			followedItem.ItemId = doc.ID;
			followedItem.Url = Microsoft.Office.Server.UserProfiles.SPSocialDataStore.SerializeUrlForStorageAsUri(new Uri(UrlUtility.EnsureTrailingSlash(doc.Web.Url) + doc.Url));
			followedItem.Title = doc.Name;
			followedItem.ItemType = FollowedItemType.Document;
			followedItem.ParentUrl = Microsoft.Office.Server.UserProfiles.SPSocialDataStore.SerializeUrlForStorageAsUri(new Uri(doc.Web.Url));
			followedItem.FileType = (string)doc["File_x0020_Type"];
			followedItem.IconUrl = Microsoft.Office.Server.UserProfiles.SPSocialDataStore.SerializeUrlForStorageAsUri(GetIconUrl(doc));
			string path = (string)doc[SPBuiltInFieldId.FileRef];
			string extension = Path.GetExtension(path);
			string text = SPUtility.HtmlTransProgID(extension);
			if (extension.StartsWith(".", StringComparison.OrdinalIgnoreCase))
			{
				extension = extension.Substring(1);
			}
			followedItem.FileTypeProgid = text;
			SPWeb web = doc.Web;
			string text2 = SPUtility.MapToServerFileRedirect(web, web.GetServerRelativeUrlFromUrl(doc.Url), text);
			string text3 = string.Empty;
			if (!string.IsNullOrEmpty(text2))
			{
				text3 = "1" + Microsoft.Office.Server.UserProfiles.SPSocialDataStore.SerializeUrlForStorage(text2);
			}
			if (text3.Length < 256)
			{
				followedItem.ServerUrlProgid = text3;
			}
			else
			{
				ULS.SendTraceTag(6136928u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Medium, "FollowedContent.CreateFollowedDocument: The URL: {0} is too long and cannot be stored for viewing through the WAC.  Treating this file as a non-office document instead.", text3);
				followedItem.ServerUrlProgid = string.Empty;
			}
			return followedItem;
		}
		throw new ArgumentNullException((doc == null) ? "doc" : "doc.ContentTypeId");
	}

	private static Uri GetIconUrl(SPListItem item)
	{
		string strProgID = item.ProgId;
		try
		{
			Guid fieldId = new Guid("{B77CDBCF-5DCE-4937-85A7-9FC202705C91}");
			string text = item[fieldId] as string;
			if (!string.IsNullOrEmpty(text))
			{
				string[] array = text.Split('|');
				if (array.Length == 3)
				{
					strProgID = SPUtility.HtmlTransProgID(array[1]);
				}
			}
		}
		catch (Exception)
		{
			ULS.SendTraceTag(2479058u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Verbose, "FollowedItem.GetIconUrl: Item does not contain IconOverlay field, using normal icon");
		}
		string baseUrlPath = "/" + SPUtility.ContextLayoutsFolder + "/images/";
		string additionalNodes = SPUtility.MapToIcon(item.Web, item.Name, strProgID, IconSize.Size32);
		return new Uri(item.Web.Site.MakeFullUrl(SPUrlUtility.CombineUrl(baseUrlPath, additionalNodes)));
	}

	private static FollowedItem CreateFollowedSite(SPWeb site, FollowedItemData data)
	{
		if (site.WebTemplateId == 21 || site.WebTemplateId == 54)
		{
			throw new FollowedContentException(FollowedContentExceptionCode.UnsupportedSite, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_UnsupportedSite", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
		}
		FollowedItem followedItem = new FollowedItem();
		followedItem.SiteId = site.Site.ID;
		followedItem.WebId = site.ID;
		followedItem.Url = Microsoft.Office.Server.UserProfiles.SPSocialDataStore.SerializeUrlForStorageAsUri(new Uri(site.Url));
		followedItem.Title = site.Title;
		followedItem.ItemType = FollowedItemType.Site;
		followedItem.Subtype = site.WebTemplateId;
		followedItem.GroupId = GetGroupIdFromWeb(site);
		if (site.SiteLogoUrl != null)
		{
			if (SPUrlUtility.IsUrlFull(site.SiteLogoUrl))
			{
				followedItem.IconUrl = Microsoft.Office.Server.UserProfiles.SPSocialDataStore.SerializeUrlForStorageAsUri(new Uri(site.SiteLogoUrl));
			}
			else
			{
				followedItem.IconUrl = Microsoft.Office.Server.UserProfiles.SPSocialDataStore.SerializeUrlForStorageAsUri(new Uri(site.Site.MakeFullUrl(site.SiteLogoUrl)));
			}
		}
		try
		{
			SPList publishedFeedListHelper = MBUtilities.GetPublishedFeedListHelper(site);
			if (publishedFeedListHelper != null)
			{
				followedItem.HasFeed = true;
			}
		}
		catch
		{
		}
		return followedItem;
	}

	internal FollowedItem RecreateByReferencedItem(SPSite site = null, SPWeb web = null)
	{
		using (new SPMonitoredScope("FollowedItem.RecreateByReferencedItem()"))
		{
			try
			{
				if (site == null)
				{
					site = new SPSite(Url.ToString());
				}
				using (site)
				{
					Microsoft.Office.Server.Social.SPSocialUtil.EnforceTenantCompatibility(SPServiceContext.Current, site, throwIfIncompatible: true);
					if (ItemType == FollowedItemType.Site)
					{
						web?.Close();
						using SPWeb sPWeb = site.OpenWeb(Url.LocalPath, requireExactUrl: true);
						if (sPWeb.Exists)
						{
							return CreateFollowedSite(sPWeb, null);
						}
						throw new FollowedContentException(FollowedContentExceptionCode.ItemDoesNotExist, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_ItemDoesNotExist", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
					}
					if (ItemType == FollowedItemType.Document)
					{
						if (web == null)
						{
							web = site.OpenWeb(Url.LocalPath, requireExactUrl: false);
						}
						using (web)
						{
							if (web.Exists)
							{
								SPListItem sPListItem;
								try
								{
									sPListItem = ((!string.IsNullOrEmpty(Url.Query)) ? FindListItemByIds(web) : web.GetListItem(Url.ToString()));
								}
								catch (FileNotFoundException)
								{
									sPListItem = FindListItemByIds(web);
								}
								catch (DirectoryNotFoundException)
								{
									sPListItem = FindListItemByIds(web);
								}
								if (sPListItem != null)
								{
									return CreateFollowedDocument(sPListItem, null);
								}
							}
						}
					}
					else if (ItemType == FollowedItemType.Unknown)
					{
						return Create(site, null, Url);
					}
				}
			}
			catch (FollowedContentException ex3)
			{
				if (ex3.ErrorCode == 10)
				{
					ULS.SendTraceTag(2433037u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.High, "FollowedContent.RecreateByReferencedItem: Not allowed to follow MySiteHost or personal sites: {0}", ex3.ToString());
				}
				else
				{
					ULS.SendTraceTag(2433038u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Unexpected, "FollowedContent.RecreateByReferencedItem: Unexpected FollowedContentException: {0}", ex3.ToString());
				}
				throw;
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(1344214u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Unexpected, "FollowedItem.RecreateByReferencedItem: Unexpected exception: {0}", ex4.ToString());
				throw;
			}
			return null;
		}
	}

	private SPListItem FindListItemByIds(SPWeb web)
	{
		using (new SPMonitoredScope("FollowedItem.FindListItemByIds()"))
		{
			return web.Lists[ListId].GetItemById(ItemId);
		}
	}

	internal static FollowedItem Create(SPSite site, SPWeb existingWeb, Uri url, FollowedItemData data = null)
	{
		using (new SPMonitoredScope("FollowedItem.Create()"))
		{
			using (new MBUtilities.SPSecCatchAccessDeniedException())
			{
				try
				{
					if (Microsoft.Office.Server.UserProfiles.SPS2SAppUtility.IsContextWeb(url))
					{
						return CreateFollowedSite(SPContext.Current.Web, data);
					}
					if (Microsoft.Office.Server.UserProfiles.SPS2SAppUtility.IsUrlOfWeb(url, existingWeb))
					{
						return CreateFollowedSite(existingWeb, data);
					}
					SPWeb sPWeb = null;
					sPWeb = ((existingWeb == null || !string.Equals(url.LocalPath, new Uri(existingWeb.Url).LocalPath, StringComparison.OrdinalIgnoreCase)) ? site.OpenWeb(url.LocalPath, requireExactUrl: true) : existingWeb);
					try
					{
						if (sPWeb.Exists)
						{
							if (string.IsNullOrEmpty(url.Query))
							{
								return CreateFollowedSite(sPWeb, data);
							}
							Guid uniqueID;
							int id;
							try
							{
								uniqueID = new Guid(HttpUtility.ParseQueryString(url.Query)["listId"]);
								id = int.Parse(HttpUtility.ParseQueryString(url.Query)["itemId"], CultureInfo.InvariantCulture);
							}
							catch (ArgumentNullException)
							{
								throw new FollowedContentException(FollowedContentExceptionCode.InvalidQueryString, SPUtility.GetLocalizedString("$Resources:osrvcore,ContentFollowingException_InvalidQueryString", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
							}
							SPListItem itemById = sPWeb.Lists[uniqueID].GetItemById(id);
							return CreateFollowedDocument(itemById, data);
						}
						using SPWeb sPWeb2 = site.OpenWeb(url.LocalPath, requireExactUrl: false);
						SPListItem listItem = sPWeb2.GetListItem(url.LocalPath);
						return CreateFollowedDocument(listItem, data);
					}
					finally
					{
						if (sPWeb != existingWeb)
						{
							sPWeb?.Close();
						}
					}
				}
				catch (FollowedContentException ex2)
				{
					ULS.SendTraceTag(2433040u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Unexpected, "FollowedContent.Follow: FollowedContentException: {0}", ex2.ToString());
					throw;
				}
				catch (FileNotFoundException ex3)
				{
					ULS.SendTraceTag(2433039u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.High, "FollowedContent.Follow: FileNotFoundException: {0}", ex3.ToString());
					throw new FollowedContentException(FollowedContentExceptionCode.ItemNotFound, ex3.Message);
				}
				catch (Exception ex4)
				{
					ULS.SendTraceTag(1344215u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.Unexpected, "FollowedContent.Follow: Unexpected exception: {0}", ex4.ToString());
					throw;
				}
			}
		}
	}

	internal FollowedItem ConvertToZone(SPUrlZone zone)
	{
		Url = Microsoft.Office.Server.UserProfiles.SPSocialDataStore.DeserializeUrlFromStorage(Url, zone);
		ParentUrl = Microsoft.Office.Server.UserProfiles.SPSocialDataStore.DeserializeUrlFromStorage(ParentUrl, zone);
		IconUrl = Microsoft.Office.Server.UserProfiles.SPSocialDataStore.DeserializeUrlFromStorage(IconUrl, zone);
		if (!string.IsNullOrEmpty(ServerUrlProgid))
		{
			string text = ServerUrlProgid.Substring(0, 1);
			string url = ServerUrlProgid.Substring(1);
			ServerUrlProgid = text + Microsoft.Office.Server.UserProfiles.SPSocialDataStore.DeserializeUrlFromStorage(url, zone);
		}
		return this;
	}

	internal static FollowedItem CreateFollowedGroup(Guid groupId, string title, Uri uri = null)
	{
		FollowedItem followedItem = new FollowedItem();
		followedItem.GroupId = groupId;
		followedItem.ItemType = FollowedItemType.Site;
		followedItem.Title = title;
		followedItem.Url = uri;
		return followedItem;
	}
}

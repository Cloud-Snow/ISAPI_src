using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text.RegularExpressions;
using System.Web;
using System.Web.Services;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code. Use the corresponding class in the <see cref="N:websvcPublishedLinksService" /> namespace instead. </summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[WebService(Namespace = "http://microsoft.com/webservices/SharePointPortalServer/PublishedLinksService", Description = "User Profile Service")]
[WebServiceBinding(ConformsTo = WsiProfiles.BasicProfile1_1)]
public class PublishedLinksService : WebService
{
	internal static void EnsureUserProfileReadPermissions()
	{
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (!contextWeb.DoesUserHavePermissions(SPBasePermissions.ViewPages))
		{
			ULS.SendTraceTag(1869375596u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Access denied calling web service for user {0}.", HttpContext.Current.User.Identity.Name);
			throw new UnauthorizedAccessException();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Use the corresponding <see cref="T:websvcPublishedLinksService.PublishedLinksService" /> class member <see cref="N:websvcPublishedLinksService" /> namespace instead.</summary>
	public PublishedLinksService()
	{
		EnsureUserProfileReadPermissions();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code. Use the corresponding <see cref="T:websvcPublishedLinksService.PublishedLinksService" /> class member <see cref="N:websvcPublishedLinksService" /> namespace instead.</summary>
	[WebMethod]
	public ServerLink[] GetLinks()
	{
		PublishedLinksSyncedListLoader publishedLinksSyncedListLoader = PublishedLinksSyncedListLoader.Get();
		Hashtable memberLinks = GetMemberLinks();
		ArrayList targetedItems = publishedLinksSyncedListLoader.GetTargetedItems();
		foreach (ServerLink item in targetedItems)
		{
			item.Title = NormalizeLinkTitle(item.Title);
			string key = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(item.Url);
			if (memberLinks.Contains(key))
			{
				item.IsMember = true;
				memberLinks.Remove(key);
			}
		}
		foreach (ServerLink value in memberLinks.Values)
		{
			targetedItems.Add(value);
		}
		ServerLink mySiteLink = GetMySiteLink();
		if (mySiteLink != null)
		{
			targetedItems.Add(mySiteLink);
		}
		ServerLink profileSiteLink = GetProfileSiteLink();
		if (profileSiteLink != null)
		{
			targetedItems.Add(profileSiteLink);
		}
		ServerLink myDocumentsLink = GetMyDocumentsLink();
		if (myDocumentsLink != null)
		{
			targetedItems.Add(myDocumentsLink);
		}
		ServerLink[] myLinks = GetMyLinks();
		if (myLinks != null)
		{
			targetedItems.AddRange(myLinks);
		}
		ServerLink[] array = (ServerLink[])targetedItems.ToArray(typeof(ServerLink));
		if (array.Length != 0)
		{
			return array;
		}
		return null;
	}

	private Hashtable GetMemberLinks()
	{
		UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
		Hashtable hashtable = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		Membership[] items = userProfile.Memberships.GetItems();
		foreach (Membership membership in items)
		{
			if (membership.MembershipGroup.Source == MembershipSource.SharePointSite)
			{
				ServerLink serverLink = new ServerLink();
				serverLink.Title = NormalizeLinkTitle(membership.MembershipGroup.DisplayName);
				serverLink.Url = membership.MembershipGroup.Url;
				serverLink.LinkType = 1L;
				serverLink.IsMember = true;
				serverLink.IsPublished = false;
				hashtable[Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(serverLink.Url)] = serverLink;
			}
		}
		return hashtable;
	}

	private static SPList GetMyBrary(SPSite personalSite)
	{
		SPList result = null;
		using (SPWeb sPWeb = personalSite.RootWeb)
		{
			if (sPWeb.AllProperties.ContainsKey("c_MySiteMyDocumentsListId"))
			{
				try
				{
					Guid uniqueId = new Guid(sPWeb.AllProperties["c_MySiteMyDocumentsListId"].ToString());
					result = sPWeb.Lists.GetList(uniqueId, fetchMetadata: true);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1357060u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}:{1}", "PublishedLinksService::GetMyBrary failed.", ex.Message);
				}
			}
		}
		return result;
	}

	private ServerLink GetMySiteLink()
	{
		UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
		string text = userProfile.MakePersonalSiteUrl();
		if (text == null)
		{
			return null;
		}
		ServerLink serverLink = new ServerLink();
		serverLink.Title = NormalizeLinkTitle(StringResourceManager.GetString("MultPages_MySite_Label"));
		serverLink.Url = text;
		serverLink.LinkType = 2L;
		serverLink.IsMember = true;
		serverLink.IsPublished = true;
		return serverLink;
	}

	private ServerLink GetProfileSiteLink()
	{
		ServerLink serverLink = new ServerLink();
		serverLink.Title = NormalizeLinkTitle(StringResourceManager.GetString("UserProfile_ProfileSite_Text"));
		serverLink.Url = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetUserProfileURL(SPServiceContext.Current, "?user=", string.Empty);
		serverLink.LinkType = 72057594037927936L;
		serverLink.IsMember = false;
		serverLink.IsPublished = true;
		return serverLink;
	}

	private ServerLink GetMyDocumentsLink()
	{
		UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
		string text = null;
		SPList sPList = null;
		using (SPSite sPSite = userProfile.PersonalSite)
		{
			if (sPSite == null)
			{
				return null;
			}
			text = sPSite.Url;
			sPList = GetMyBrary(sPSite);
			if (sPList == null)
			{
				foreach (SPList list in sPSite.RootWeb.Lists)
				{
					if (list.BaseType == SPBaseType.DocumentLibrary && (sPList == null || list.Title == StringResourceManager.GetString("PersonalSiteOnet_List_MyDocuments")))
					{
						sPList = list;
					}
				}
			}
			if (sPList != null)
			{
				text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(text) + sPList.RootFolder.Url;
			}
		}
		if (sPList == null)
		{
			return null;
		}
		ServerLink serverLink = new ServerLink();
		serverLink.Title = NormalizeLinkTitle(sPList.Title);
		serverLink.Url = text;
		serverLink.LinkType = 144115188075855872L;
		serverLink.IsMember = false;
		serverLink.IsPublished = true;
		return serverLink;
	}

	private static ServerLink[] GetMyLinks()
	{
		List<ServerLink> list = new List<ServerLink>();
		UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
		if (userProfile != null)
		{
			QuickLinkManager quickLinks = userProfile.QuickLinks;
			QuickLink[] items = quickLinks.GetItems();
			foreach (QuickLink quickLink in items)
			{
				long num = 0L;
				switch (quickLink.GroupType)
				{
				case QuickLinkGroupType.DocumentLibrary:
					num = 33554432L;
					break;
				case QuickLinkGroupType.AssetLibrary:
					num = 268435456L;
					break;
				case QuickLinkGroupType.ProcessRepository:
					num = 536870912L;
					break;
				default:
					continue;
				}
				ServerLink serverLink = new ServerLink();
				serverLink.LinkType = 0x1000000000000000L | num;
				serverLink.Title = quickLink.Title;
				serverLink.Url = quickLink.Url;
				serverLink.IsMember = false;
				serverLink.IsPublished = false;
				list.Add(serverLink);
			}
		}
		return list.ToArray();
	}

	internal static string NormalizeLinkTitle(string linkTitle)
	{
		return Regex.Replace(linkTitle, "[\\\\/:*?\"<>|]+", string.Empty, RegexOptions.Compiled);
	}
}

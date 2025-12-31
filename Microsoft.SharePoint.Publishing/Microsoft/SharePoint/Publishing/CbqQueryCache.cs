using System;
using System.Data;
using System.Security.Permissions;
using System.Web;
using System.Web.Caching;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Caches the <see cref="T:Microsoft.SharePoint.Publishing.CbqQueryVersionInfo" /> for a specified Content Query Web Part. This class cannot be inherited.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CbqQueryCache
{
	internal class CbqQueryInfo
	{
		public CbqQueryVersionInfo checkoutVersion;

		public CbqQueryVersionInfo minorVersion;

		public CbqQueryVersionInfo majorVersion;

		public bool checkoutVersionCached;

		public bool minorVersionCached;

		public bool majorVersionCached;

		public Guid scopeId;

		public string pageCheckedOutBy;

		public DraftVisibilityType draftVersionVisibility;
	}

	private enum UserViewPerm
	{
		CacheMiss,
		CheckedOut,
		Minor,
		Major,
		None
	}

	private string webUrl;

	private Guid pageGuid;

	private Guid webpartGuid;

	private bool queryCacheMiss;

	private CbqQueryInfo queryInfo;

	private Cache feedCache;

	private int feedCacheTime;

	private string queryString;

	private CbqQueryVersionInfo userQueryVersionInfo;

	/// <summary>Returns the version of the Content Query Web Part for the current user.</summary>
	/// <returns>CbqQueryVersion for the current user.</returns>
	public CbqQueryVersionInfo UserQueryVersionInfo => userQueryVersionInfo;

	public CbqQueryCache(Cache feed, string web, Guid page, Guid webpart, int cacheTime, string query)
	{
		webUrl = web;
		pageGuid = page;
		webpartGuid = webpart;
		feedCache = feed;
		feedCacheTime = cacheTime;
		queryString = query;
		FetchCbqQueryInfoFromCache();
		userQueryVersionInfo = FetchUserCbqQuery();
	}

	private SPBasePermissions RequiredRightsForDraftVersion()
	{
		return queryInfo.draftVersionVisibility switch
		{
			DraftVisibilityType.Approver => SPBasePermissions.ApproveItems, 
			DraftVisibilityType.Author => SPBasePermissions.EditListItems, 
			DraftVisibilityType.Reader => SPBasePermissions.OpenItems, 
			_ => SPBasePermissions.FullMask, 
		};
	}

	private string GuidToQueryInfoKey()
	{
		return queryString;
	}

	private void FetchCbqQueryInfoFromCache()
	{
		string key = GuidToQueryInfoKey();
		queryInfo = (CbqQueryInfo)feedCache.Get(key);
		queryCacheMiss = queryInfo == null;
		if (queryInfo == null)
		{
			queryInfo = new CbqQueryInfo();
			FetchCbqQueryInfoFromPage(userKnownCanSeeDraft: false);
			feedCache.Insert(key, queryInfo, null, DateTime.Now.AddSeconds(feedCacheTime), TimeSpan.Zero);
		}
	}

	private void FetchCbqQueryInfoFromPage(bool userKnownCanSeeDraft)
	{
		SPSite site = SPContext.Current.Site;
		using SPWeb sPWeb = site.OpenWeb(webUrl);
		SPFile file = sPWeb.GetFile(pageGuid);
		if (file.Item == null)
		{
			throw new UnauthorizedAccessException();
		}
		queryInfo.scopeId = file.Item.RoleAssignments.Id;
		SPList sPList = sPWeb.Lists[file.ParentFolder.ContainingDocumentLibrary];
		queryInfo.draftVersionVisibility = sPList.DraftVersionVisibility;
		if (file.CheckOutType != SPFile.SPCheckOutType.None)
		{
			try
			{
				queryInfo.pageCheckedOutBy = file.CheckedOutBy.Sid;
			}
			catch (SPException)
			{
				queryInfo.pageCheckedOutBy = CommonUtilities.GetCheckoutUserName(file);
			}
		}
		else
		{
			queryInfo.pageCheckedOutBy = string.Empty;
		}
		ContentByQueryWebPart contentByQueryWebPart = FetchCbq(file);
		if (!contentByQueryWebPart.FeedEnabled)
		{
			throw new InvalidOperationException();
		}
		CbqQueryVersionInfo cbqQueryVersionInfo = contentByQueryWebPart.BuildCbqQueryVersionInfo();
		if (sPWeb.CurrentUser != null && sPWeb.CurrentUser.Sid == queryInfo.pageCheckedOutBy)
		{
			queryInfo.checkoutVersion = cbqQueryVersionInfo;
			queryInfo.checkoutVersionCached = true;
			return;
		}
		if (file.MinorVersion != 0)
		{
			queryInfo.minorVersion = cbqQueryVersionInfo;
			queryInfo.minorVersionCached = true;
			return;
		}
		queryInfo.majorVersion = cbqQueryVersionInfo;
		queryInfo.majorVersionCached = true;
		if (userKnownCanSeeDraft)
		{
			queryInfo.minorVersion = null;
			queryInfo.minorVersionCached = true;
		}
	}

	private ContentByQueryWebPart FetchCbq(SPFile page)
	{
		SPLimitedWebPartManager limitedWebPartManager = page.GetLimitedWebPartManager(PersonalizationScope.Shared);
		SPLimitedWebPartCollection webParts = limitedWebPartManager.WebParts;
		System.Web.UI.WebControls.WebParts.WebPart webPart = webParts[webpartGuid];
		return (ContentByQueryWebPart)webPart;
	}

	private CbqQueryVersionInfo FetchUserCbqQuery()
	{
		UserViewPerm userViewPerm = UserViewPerm.None;
		if (queryCacheMiss)
		{
			userViewPerm = UserViewPerm.CacheMiss;
		}
		else if (!HttpContext.Current.User.Identity.IsAuthenticated)
		{
			if (!queryInfo.majorVersionCached)
			{
				FetchCbqQueryInfoFromPage(userKnownCanSeeDraft: false);
			}
			userViewPerm = UserViewPerm.Major;
		}
		else if (queryInfo.pageCheckedOutBy == SPContext.Current.Web.CurrentUser.Sid)
		{
			if (!queryInfo.checkoutVersionCached)
			{
				FetchCbqQueryInfoFromPage(userKnownCanSeeDraft: false);
			}
			userViewPerm = UserViewPerm.CheckedOut;
		}
		else
		{
			ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
			SPBasePermissions effectivePermissions = managerForContextSite.AclCache.GetEffectivePermissions(queryInfo.scopeId, SPContext.Current.Web);
			if ((effectivePermissions & SPBasePermissions.ViewListItems) != SPBasePermissions.ViewListItems)
			{
				throw new UnauthorizedAccessException();
			}
			SPBasePermissions sPBasePermissions = RequiredRightsForDraftVersion();
			if ((effectivePermissions & sPBasePermissions) == sPBasePermissions)
			{
				if (!queryInfo.minorVersionCached)
				{
					FetchCbqQueryInfoFromPage(userKnownCanSeeDraft: true);
				}
				userViewPerm = UserViewPerm.Minor;
			}
			else
			{
				if (!queryInfo.majorVersionCached)
				{
					FetchCbqQueryInfoFromPage(userKnownCanSeeDraft: false);
				}
				userViewPerm = UserViewPerm.Major;
			}
		}
		if (userViewPerm <= UserViewPerm.CheckedOut && queryInfo.checkoutVersionCached)
		{
			return queryInfo.checkoutVersion;
		}
		if (userViewPerm <= UserViewPerm.Minor && queryInfo.minorVersionCached && queryInfo.minorVersion != null)
		{
			return queryInfo.minorVersion;
		}
		if (userViewPerm <= UserViewPerm.Major && queryInfo.majorVersionCached)
		{
			return queryInfo.majorVersion;
		}
		throw new UnauthorizedAccessException();
	}

	/// <summary>Retrieve the cache data based on the <see cref="T:Microsoft.SharePoint.Publishing.CrossListQueryInfo" /> specification.</summary>
	/// <returns>Cache data that is based on the CrossListQueryInfo specification.</returns>
	/// <param name="site">
	///   <see cref="T:Microsoft.SharePoint.SPSite" /> object that is used to retrieve the data.</param>
	public DataTable GetSiteData(SPSite site)
	{
		CbqQueryVersionInfo cbqQueryVersionInfo = UserQueryVersionInfo;
		CrossListQueryCache crossListQueryCache = new CrossListQueryCache(cbqQueryVersionInfo.VersionCrossListQueryInfo);
		SiteDataResults siteDataResults = crossListQueryCache.GetSiteDataResults(site, useSpQueryOnList: true);
		return siteDataResults.Data;
	}
}

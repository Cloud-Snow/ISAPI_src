using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents the top-level object for managing keywords and best bets in Enterprise Search.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Keywords
{
	internal SearchServiceApplicationProxy searchAdminProxy;

	internal Uri siteUrl;

	private Uri _owningSiteUrl;

	private Guid _siteId;

	internal KeywordCollection specialTerms;

	internal BestBetCollection bestBets;

	internal SPSite OwningSite => new SPSite(_owningSiteUrl.ToString());

	internal Guid SiteID => _siteId;

	/// <summary>Gets the collection of keywords for the site associated with this instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.Keywords" /> class.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.KeywordCollection" /> object representing the site's collection of keywords.</returns>
	public KeywordCollection AllKeywords => specialTerms;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.Keywords" /> class.</summary>
	/// <param name="searchContext"></param>
	/// <param name="url">A System.Uri object that specifies the URL for the site associated with this instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.Keywords" /> class.</param>
	[Obsolete("This constructor is deprecated now.")]
	public Keywords(SearchContext searchContext, Uri url)
	{
		if (searchContext == null || searchContext.SearchApplication == null)
		{
			throw new ArgumentException("searchContext");
		}
		Initialize((SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(searchContext.ServiceContext), url);
	}

	[Obsolete("This constructor is deprecated now.")]
	public Keywords(SearchServiceApplication searchApp, Uri url)
	{
		if (searchApp == null)
		{
			throw new ArgumentNullException("searchApp");
		}
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			throw new InvalidOperationException();
		}
		SearchServiceProxy value = local.ServiceProxies.GetValue<SearchServiceProxy>();
		if (value == null)
		{
			throw new SearchServiceNotFoundException();
		}
		SPServiceApplicationProxyCollection applicationProxies = value.ApplicationProxies;
		if (applicationProxies == null)
		{
			throw new SearchServiceNotFoundException();
		}
		SearchServiceApplicationProxy searchServiceApplicationProxy = applicationProxies.GetValue<SearchServiceApplicationProxy>(searchApp.Name);
		if (searchServiceApplicationProxy == null)
		{
			foreach (SPServiceApplicationProxy item in applicationProxies)
			{
				searchServiceApplicationProxy = item as SearchServiceApplicationProxy;
				if (!(searchServiceApplicationProxy == null) && searchApp.IsConnected(searchServiceApplicationProxy))
				{
					break;
				}
			}
		}
		if (searchServiceApplicationProxy == null)
		{
			throw new SearchServiceNotFoundException();
		}
		Initialize(searchServiceApplicationProxy, url);
	}

	public Keywords(SearchServiceApplicationProxy searchAdminProxy, Uri url)
	{
		if (searchAdminProxy == null)
		{
			throw new ArgumentNullException("searchAdminProxy");
		}
		Initialize(searchAdminProxy, url);
	}

	private void Initialize(SearchServiceApplicationProxy searchAdminProxy, Uri url)
	{
		if (url == null)
		{
			throw new ArgumentNullException("url");
		}
		if (searchAdminProxy == null)
		{
			throw new ArgumentNullException("searchAdminProxy");
		}
		_owningSiteUrl = url;
		using (SPSite sPSite = new SPSite(url.ToString()))
		{
			_siteId = sPSite.ID;
			Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSiteAuditor(sPSite);
		}
		bestBets = new BestBetCollection(this);
		specialTerms = new KeywordCollection(this);
		siteUrl = url;
		this.searchAdminProxy = searchAdminProxy;
	}

	/// <summary>Gets all the best bets for the site associated with this instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.Keywords" /> class. </summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.BestBetCollection" /> object representing the site's collection of best bets.</returns>
	public BestBetCollection GetAllBestBets()
	{
		return bestBets;
	}

	/// <summary>Returns all keywords that match the specified filter and value for the site associated with this instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.Keywords" /> class.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.KeywordCollection" /> object representing the collection of keywords from the site that match the specified filter and value.</returns>
	/// <param name="view">A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.KeywordView" /> enumeration specifying the keyword status.</param>
	/// <param name="filter">A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.KeywordFilter" /> enumeration specifying the keyword property value to filter the specified value against.</param>
	/// <param name="value">A string specifying the value to match against the keyword filter.</param>
	public KeywordCollection GetFilteredKeywords(KeywordView view, KeywordFilter filter, string value)
	{
		return new KeywordCollection(this, view, filter, value);
	}

	/// <summary>Returns all best bets that match the specified filter and value for the site associated with this instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.Keywords" /> class.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.BestBetCollection" /> object representing the collection of best bets from the site that match the specified filter and value.</returns>
	/// <param name="filter">A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.BestBetFilter" /> enumeration specifying the best bet property value to filter the specified value against.</param>
	/// <param name="value">A string specifying the value to match against the best bet filter.</param>
	public BestBetCollection GetFilteredBestBets(BestBetFilter filter, string value)
	{
		return new BestBetCollection(this, filter, value);
	}
}

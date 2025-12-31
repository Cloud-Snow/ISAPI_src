using System;
using System.Security;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents the top-level object for administration of the content sources for a Shared Services Provider's (SSP) search service.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Content
{
	private SearchServiceApplication parent;

	private ContentSourceCollection contentSources;

	private ExtensionCollection extensionList;

	private CrawlRuleCollection crawlRules;

	private CrawlMappingCollection crawlMappings;

	private ContentStateInternal state;

	private DateTime lastRefresh;

	private SearchContext searchContext;

	private static readonly TimeSpan GauranteedFreshInterval = new TimeSpan(0, 0, 5);

	private ContentStateInternal State
	{
		get
		{
			if (state == null)
			{
				state = SearchApplication.SearchApi.GetContentState();
			}
			return state;
		}
	}

	/// <summary>Gets the default account used by the crawler.</summary>
	/// <returns>A string that contains the account name.</returns>
	public string DefaultGatheringAccount
	{
		get
		{
			RefreshIfNeeded();
			string text = State.defaultGatheringAccount;
			if (string.IsNullOrEmpty(text))
			{
				SearchService service = SearchService.GetService(parent.Farm);
				text = service.ProcessIdentity.Username;
			}
			return text;
		}
	}

	/// <summary>Gets a list of all the client certificates available to the crawler to use for the crawl rules.</summary>
	/// <returns>A string array that contains the client certificate names.</returns>
	public string[] ClientCertificateNames
	{
		get
		{
			RefreshIfNeeded();
			return State.clientCertificateNames;
		}
	}

	/// <summary>Gets the collection of content sources for the Shared Services Provider's search service.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.ContentSourceCollection" /> object containing a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.ContentSource" /> objects that represent content sources.</returns>
	public ContentSourceCollection ContentSources
	{
		get
		{
			if (contentSources == null)
			{
				contentSources = new ContentSourceCollection(this);
			}
			return contentSources;
		}
	}

	/// <summary>Gets the list of file name extensions.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.ExtensionCollection" /> object containing a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.Extension" /> objects that represent file name extensions.</returns>
	public ExtensionCollection ExtensionList
	{
		get
		{
			if (extensionList == null)
			{
				extensionList = new ExtensionCollection(this);
			}
			return extensionList;
		}
	}

	/// <summary>Gets the collection of crawl rules for a Shared Services Provider's search service.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRuleCollection" /> object containing a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlRule" /> objects representing crawl rules.</returns>
	public CrawlRuleCollection CrawlRules
	{
		get
		{
			if (crawlRules == null)
			{
				crawlRules = new CrawlRuleCollection(this);
			}
			return crawlRules;
		}
	}

	/// <summary>Gets the collection of crawl mappings for a Shared Services Provider's search service.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlMappingCollection" /> object containing a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.CrawlMapping" /> objects that represent crawl mappings.</returns>
	public CrawlMappingCollection CrawlMappings
	{
		get
		{
			if (crawlMappings == null)
			{
				crawlMappings = new CrawlMappingCollection(this);
			}
			return crawlMappings;
		}
	}

	/// <summary>Gets the search context for the Shared Services Provider's search service. </summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object representing the search service.</returns>
	[Obsolete("This property is deprecated.")]
	public SearchContext Parent
	{
		get
		{
			if (searchContext == null)
			{
				searchContext = SearchContext.GetContext(SearchApplication);
			}
			return searchContext;
		}
	}

	public SearchServiceApplication SearchApplication => parent;

	/// <summary>Gets an array of active documents for a Shared Services Provider.</summary>
	/// <returns>A string array containing the active documents.</returns>
	public string[] ActiveDocuments
	{
		get
		{
			RefreshIfNeeded();
			return State.activeDocuments;
		}
	}

	/// <summary>Gets or sets the time-out value.</summary>
	/// <returns>A 32-bit integer representing the time-out value.</returns>
	public int RetryLimit
	{
		get
		{
			return State.retryLimit;
		}
		set
		{
			Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "RetryLimit", 0, int.MaxValue);
			SearchApplication.SearchApi.SetRetryLimit(value);
			State.retryLimit = value;
		}
	}

	/// <summary>Gets a Boolean value indicating whether the search service is configured to crawl Lotus Notes content.</summary>
	/// <returns>true if the search service is configured to crawl Lotus Notes content; otherwise, false. </returns>
	public bool LotusNotesConfigured
	{
		get
		{
			RefreshIfNeeded();
			return State.lotusNotesConfigured;
		}
	}

	/// <summary>Gets the list of Lotus Notes servers that are known to the Shared Services Provider's search service.</summary>
	/// <returns>A string array containing the names of Lotus Notes servers.</returns>
	public string[] ListKnownLotusNotesServers
	{
		get
		{
			RefreshIfNeeded();
			return State.listKnownLotusNotesServers;
		}
	}

	private void Initialize(SearchServiceApplication searchApp)
	{
		parent = searchApp;
		lastRefresh = DateTime.Now - TimeSpan.FromHours(1.0);
	}

	private void RefreshIfNeeded()
	{
		if ((DateTime.Now - lastRefresh).CompareTo(GauranteedFreshInterval) > 0)
		{
			state = SearchApplication.SearchApi.GetContentState();
			lastRefresh = DateTime.Now;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.Content" /> class.</summary>
	/// <param name="searchContext"></param>
	[Obsolete("This constructor is deprecated now.")]
	public Content(SearchContext searchContext)
	{
		if (searchContext == null || searchContext.SearchApplication == null)
		{
			throw new ArgumentException("searchContext");
		}
		Initialize(searchContext.SearchApplication);
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
	}

	public Content(SearchServiceApplication searchApp)
	{
		if (searchApp == null)
		{
			throw new ArgumentNullException("searchApp");
		}
		Initialize(searchApp);
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
	}

	/// <summary>Sets the default crawler account and password. </summary>
	/// <param name="account">A string that contains the name of the crawler account.</param>
	/// <param name="password">A string that contains the password for the crawler account.</param>
	public void SetDefaultGatheringAccount(string account, SecureString password)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		SearchApplication.SearchApi.SetDefaultGatheringAccount(account, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SecureStringToString(password));
		State.defaultGatheringAccount = account;
	}

	/// <summary>Returns the list of Lotus Notes databases for a specified server.</summary>
	/// <returns>A string array that contains the database name for each Lotus Notes database.</returns>
	/// <param name="serverName">A string containing the name of a Lotus Notes server.</param>
	public string[] ListKnownLotusNotesDatabases(string serverName)
	{
		return SearchApplication.SearchApi.ListKnownLotusNotesDatabases(serverName);
	}

	/// <summary>Returns a Boolean value indicating whether a crawl in progress can be deleted. </summary>
	/// <returns>true if a delete crawl is in progress; otherwise, false.</returns>
	public bool DeleteCrawlInProgress()
	{
		return SearchApplication.SearchApi.IsDeleteCrawlInProgress();
	}

	/// <summary>Pauses all content-related activity for a Shared Services Provider's search service.</summary>
	public void PauseBackgroundActivity()
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		SearchApplication.SearchApi.PauseSearchApplication(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SearchApplicationPauseReason.SAPR_PAUSE_FOR_EXTERNAL_REQUEST);
	}

	/// <summary>Resumes content-related activity for a Shared Services Provider's search service.</summary>
	public void ResumeBackgroundActivity()
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(parent, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		SearchApplication.SearchApi.SetRequestToResumeSearchApplication(128, canWait: true);
		bool flag = false;
		while (!flag)
		{
			Thread.Sleep(10000);
			flag = SearchApplication.SearchApi.IsSearchApplicationResumed(128);
		}
	}
}

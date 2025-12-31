using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Security.Principal;
using System.Threading;
using System.Web;
using System.Xml;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Audit.Schema.SLAPI.SharePoint;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.AppModel;
using Microsoft.Office.Server.Search.Utilities;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>The base class for executing search queries using the Enterprise Search query object model.  Defines the properties and methods that are shared by the <see cref="T:Microsoft.Office.Server.Search.Query.FullTextSqlQuery" /> and <see cref="T:Microsoft.Office.Server.Search.Query.KeywordQuery" /> classes.</summary>
[ClientCallableType(Name = "Query", ServerTypeId = "{506FBB38-B10C-4cb3-80A0-9003A85B56ED}", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[KnownType(typeof(FullTextSqlQuery))]
[KnownType(typeof(KeywordQuery))]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class Query : IDisposable
{
	internal const string TryCachePropertyName = "TryCache";

	internal const string RestrictToGroupsPropertyName = "RestrictToGroups";

	private QueryProperties _QueryProperties;

	private ISearchQueryServiceApplication _QueryProxy;

	private bool _CorrelationInitialized;

	private bool _ProxyFiltered;

	private QueryInfo _QueryInfo;

	private SPWeb _Web;

	private SPContext _Context;

	private bool _ShouldDisposeWeb;

	private bool _ShouldDisposeSite;

	private SPContext _CurrentContext;

	private bool ignoreSafeQueryPropertiesTemplateUrl = true;

	private VariantConfigurationSnapshot _snapshot;

	private static Microsoft.Office.Server.Search.Query.ISearchResultsCache searchQueryResultsCache;

	[DataMember]
	internal QueryProperties QueryProperties
	{
		get
		{
			return _QueryProperties;
		}
		set
		{
			_QueryProperties = value;
		}
	}

	internal ISearchQueryServiceApplication QueryProxy
	{
		get
		{
			return FilterQueryProxy();
		}
		set
		{
			_QueryProxy = value;
		}
	}

	public QueryInfo QueryInfo
	{
		get
		{
			if (_QueryInfo == null)
			{
				_QueryInfo = new QueryInfo();
			}
			return _QueryInfo;
		}
		internal set
		{
			_QueryInfo = value;
		}
	}

	public IPropertyCollection Properties => _QueryProperties;

	/// <summary>Gets the collection of hit highlighted properties for the query.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Collections.Specialized.StringCollection" />
	/// .</returns>
	public StringCollection HitHighlightedProperties => _QueryProperties.HitHighlightedProperties;

	[ClientCallableProperty(Name = "HitHighlightedProperties", RequiredRight = ResourceRight.None)]
	public ClientStringCollection HitHighlightedProperties_Client => new ClientStringCollection(_QueryProperties.HitHighlightedProperties);

	/// <summary>Gets the site the search query is executed from.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.SPSite" />
	/// .</returns>
	public SPSite Site
	{
		get
		{
			if (_Context != null)
			{
				return _Context.Site;
			}
			return null;
		}
	}

	internal SPWebApplication WebApplication
	{
		get
		{
			SPWebApplication result = null;
			if (Site != null)
			{
				result = Site.WebApplication;
			}
			return result;
		}
	}

	/// <summary>Gets the originating URL zone for the query request.</summary>
	/// <returns>A value from the Microsoft.SharePoint.Administration.SPUrlZone enumeration specifying the URL zone.</returns>
	public SPUrlZone UrlZone
	{
		get
		{
			return QueryProperties.UrlZone;
		}
		internal set
		{
			QueryProperties.UrlZone = value;
		}
	}

	/// <summary>Gets or sets the site URL for the search query.</summary>
	/// <returns>A System.Uri object that represents the site's URL.</returns>
	public Uri SiteContext
	{
		get
		{
			if (_Web == null)
			{
				return null;
			}
			Uri requestUri = new Uri(_Web.Url);
			SPFarm local = SPFarm.Local;
			return local.AlternateUrlCollections.RebaseUriWithAlternateUri(requestUri, UrlZone);
		}
		set
		{
			UrlZone = SPUrlZone.Default;
			if (value == null)
			{
				return;
			}
			try
			{
				SPWeb sPWeb = new SPSite(value.ToString()).OpenWeb();
				SetSPContext(sPWeb);
				SetWeb(sPWeb, shouldDispose: true);
			}
			catch (FileNotFoundException innerException)
			{
				throw new Microsoft.Office.Server.Search.WebControls.SrhdcNoInternalUrlException(innerException);
			}
		}
	}

	/// <summary>Gets or sets the authentication type for the query.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Query.QueryAuthenticationType" /> enumeration.</returns>
	public QueryAuthenticationType AuthenticationType
	{
		get
		{
			return QueryProperties.AuthenticationType;
		}
		set
		{
			QueryProperties.AuthenticationType = value;
		}
	}

	/// <summary>Gets or sets the text for the search query.</summary>
	/// <returns>A string containing the query text.</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public string QueryText
	{
		get
		{
			return QueryProperties.QueryText;
		}
		set
		{
			QueryProperties.QueryText = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public string QueryTemplate
	{
		get
		{
			return QueryProperties.QueryTemplate;
		}
		set
		{
			QueryProperties.QueryTemplate = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public Dictionary<string, bool> QueryTemplateParameters => QueryProperties.QueryTemplateParameters;

	/// <summary>Gets or sets a Boolean value that specifies whether stemming is enabled. </summary>
	/// <returns>true if the stemming is enabled; otherwise, false.</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool EnableStemming
	{
		get
		{
			return QueryProperties.EnableStemming;
		}
		set
		{
			QueryProperties.EnableStemming = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the phonetic forms of the query terms are used to find matches.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .  true if phonetic forms are used; otherwise, false.  The default value is false.</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool EnablePhonetic
	{
		get
		{
			return QueryProperties.EnablePhonetic;
		}
		set
		{
			QueryProperties.EnablePhonetic = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the exact terms in the search query are used to find matches, or if nicknames are used as well.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .  true if nicknames are used; otherwise, false, if the exact terms are used.  The default value is false.  </returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool EnableNicknames
	{
		get
		{
			return QueryProperties.EnableNicknames;
		}
		set
		{
			QueryProperties.EnableNicknames = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the search query should execute if the query text contains only noise words.</summary>
	/// <returns>true if search queries containing only noise words are executed; otherwise, false.</returns>
	public bool IgnoreAllNoiseQuery
	{
		get
		{
			return QueryProperties.IgnoreAllNoiseQuery;
		}
		set
		{
			QueryProperties.IgnoreAllNoiseQuery = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether duplicate items should be removed from the search results. </summary>
	/// <returns>true if duplicate items are removed from the search results; otherwise, false.</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool TrimDuplicates
	{
		get
		{
			return QueryProperties.TrimDuplicates;
		}
		set
		{
			QueryProperties.TrimDuplicates = value;
		}
	}

	/// <summary>Gets or sets first row included in the search results. </summary>
	/// <returns>A 32-bit integer representing the row index.  The default value is 1.</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public int StartRow
	{
		get
		{
			return QueryProperties.StartRow;
		}
		set
		{
			QueryProperties.StartRow = value;
		}
	}

	/// <summary>Gets or sets the maximum number of rows returned in the search results.</summary>
	/// <returns>A 32-bit integer representing the maximum number of rows that will be returned in search results.</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public int RowLimit
	{
		get
		{
			return QueryProperties.RowLimit;
		}
		set
		{
			QueryProperties.RowLimit = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public int RowsPerPage
	{
		get
		{
			return QueryProperties.RowsPerPage;
		}
		set
		{
			QueryProperties.RowsPerPage = value;
		}
	}

	/// <summary>Used by <see cref="N:Microsoft.Office.Server.Search.WebControls.SearchPagingWebPart" /> to determine the minimum value required for rendering page links.</summary>
	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public int TotalRowsExactMinimum
	{
		get
		{
			return QueryProperties.TotalRowsExactMinimum;
		}
		set
		{
			QueryProperties.TotalRowsExactMinimum = value;
		}
	}

	/// <summary>Gets or sets the number of sentences to include in the hit-highlighted summary.</summary>
	/// <returns>A 32-bit integer representing the number of sentences.  The default value is 3.</returns>
	public int HighlightedSentenceCount
	{
		get
		{
			return QueryProperties.SummaryLength / 90;
		}
		set
		{
			if (value > 10)
			{
				throw new ArgumentOutOfRangeException("value", value, "HighlightedSentenceCount must be between 1 and 10");
			}
			QueryProperties.SummaryLength = value * 90;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public int SummaryLength
	{
		get
		{
			return QueryProperties.SummaryLength;
		}
		set
		{
			QueryProperties.SummaryLength = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public int MaxSnippetLength
	{
		get
		{
			return QueryProperties.MaxSnippetLength;
		}
		set
		{
			QueryProperties.MaxSnippetLength = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public int DesiredSnippetLength
	{
		get
		{
			return QueryProperties.DesiredSnippetLength;
		}
		set
		{
			QueryProperties.DesiredSnippetLength = value;
		}
	}

	/// <summary>Gets or sets the amount of time, in milliseconds, before the query request times out.   </summary>
	/// <returns>A 32-bit integer representing the number of milliseconds. </returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public int Timeout
	{
		get
		{
			return QueryProperties.Timeout;
		}
		set
		{
			QueryProperties.Timeout = value;
		}
	}

	/// <summary>Gets or sets a value that specifies whether the query returns results that contain all or any of the specified search terms. </summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Query.KeywordInclusion" /> enumeration.</returns>
	public KeywordInclusion KeywordInclusion
	{
		get
		{
			return QueryProperties.KeywordInclusion;
		}
		set
		{
			QueryProperties.KeywordInclusion = value;
		}
	}

	/// <summary>Gets or sets the locale for the query.</summary>
	/// <returns>A System.Globalization.CultureInfo object that specifies the locale ID.</returns>
	public CultureInfo Culture
	{
		get
		{
			return QueryProperties.Culture;
		}
		set
		{
			QueryProperties.Culture = value;
		}
	}

	[ClientCallableProperty(Name = "Culture", RequiredRight = ResourceRight.None)]
	public int Culture_Client
	{
		get
		{
			if (Culture != null)
			{
				return Culture.LCID;
			}
			return -1;
		}
		set
		{
			CultureInfo cultureInfo = null;
			if (value >= 0)
			{
				try
				{
					cultureInfo = new CultureInfo(value);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(120897u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "Culture_Client::Constructing CultureInfo from '{0}' failed: {1}", value, ex);
				}
			}
			else
			{
				ULS.SendTraceTag(3991170u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "Culture_Client::Constructing CultureInfo from negative values is illegal");
			}
			if (cultureInfo != null)
			{
				Culture = cultureInfo;
			}
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public int UILanguage
	{
		get
		{
			return QueryProperties.UILanguage;
		}
		set
		{
			QueryProperties.UILanguage = value;
		}
	}

	/// <summary>Specifies the ID of the ranking model to use for the query.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public string RankingModelId
	{
		get
		{
			return QueryProperties.RankingModelId;
		}
		set
		{
			QueryProperties.RankingModelId = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool EnableInterleaving
	{
		get
		{
			return QueryProperties.EnableInterleaving;
		}
		set
		{
			QueryProperties.EnableInterleaving = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool EnableQueryRules
	{
		get
		{
			return QueryProperties.EnableQueryRules;
		}
		set
		{
			QueryProperties.EnableQueryRules = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool BypassResultTypes
	{
		get
		{
			return QueryProperties.BypassResultTypes;
		}
		set
		{
			QueryProperties.BypassResultTypes = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool ProcessBestBets
	{
		get
		{
			return QueryProperties.ProcessBestBets;
		}
		set
		{
			QueryProperties.ProcessBestBets = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool ProcessPersonalFavorites
	{
		get
		{
			return QueryProperties.ProcessPersonalFavorites;
		}
		set
		{
			QueryProperties.ProcessPersonalFavorites = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool EnableOrderingHitHighlightedProperty
	{
		get
		{
			return QueryProperties.EnableOrderingHitHighlightedProperty;
		}
		set
		{
			QueryProperties.EnableOrderingHitHighlightedProperty = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public int HitHighlightedMultivaluePropertyLimit
	{
		get
		{
			return QueryProperties.HitHighlightedMultivaluePropertyLimit;
		}
		set
		{
			QueryProperties.HitHighlightedMultivaluePropertyLimit = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public string ClientType
	{
		get
		{
			return QueryProperties.ClientType;
		}
		set
		{
			QueryProperties.ClientType = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public string ImpressionID
	{
		get
		{
			return QueryProperties.ImpressionID;
		}
		set
		{
			QueryProperties.ImpressionID = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public int BlockDedupeMode
	{
		get
		{
			return QueryProperties.BlockDedupeMode;
		}
		set
		{
			QueryProperties.BlockDedupeMode = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool GenerateBlockRankLog
	{
		get
		{
			return QueryProperties.GenerateBlockRankLog;
		}
		set
		{
			QueryProperties.GenerateBlockRankLog = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Uri" />
	/// .</returns>
	public Uri DirectServiceEndpointUri { get; set; }

	public Uri DirectImsEndpointUri
	{
		get
		{
			return QueryProperties.DirectImsEndpointUri;
		}
		set
		{
			QueryProperties.DirectImsEndpointUri = value;
		}
	}

	/// <summary>Content under construction.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Query.QueryPersonalizationData" />
	/// .</returns>
	public QueryPersonalizationData PersonalizationData
	{
		get
		{
			return QueryProperties.PersonalizationData;
		}
		set
		{
			QueryProperties.PersonalizationData = value;
		}
	}

	[ClientCallable(Name = "PersonalizationData")]
	public QueryPersonalizationData PersonalizationData_Client
	{
		get
		{
			return new QueryPersonalizationData(QueryProperties.PersonalizationData.UserId);
		}
		set
		{
			QueryProperties.PersonalizationData = new QueryPersonalizationData(value.UserId);
		}
	}

	/// <summary>Specifies the unique identifier of the search partition that MUST be used for this search query.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Guid" />
	/// .</returns>
	public Guid PartitionId
	{
		get
		{
			return QueryProperties.PartitionId;
		}
		set
		{
			QueryProperties.PartitionId = value;
		}
	}

	/// <summary>Gets the search provider used for the search query</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Query.SearchProvider" />
	/// .</returns>
	public SearchProvider ResultsProvider
	{
		get
		{
			return QueryProperties.ResultsProvider;
		}
		set
		{
			QueryProperties.ResultsProvider = value;
		}
	}

	/// <summary>Gets or sets a value that specifies the search result type.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Query.ResultType" /> enumeration.</returns>
	[Obsolete("It's not required to specify which types of ResultTables should be returned anymore, since all of them are returned by default.")]
	public ResultType ResultTypes
	{
		get
		{
			return QueryProperties.ResultTypes;
		}
		set
		{
			QueryProperties.ResultTypes = value;
		}
	}

	/// <summary>Gets or sets the suggested query processor behavior for the query.</summary>
	/// <returns>
	/// Returns <see cref="T:Microsoft.Office.Server.Search.Query.QueryHint" />.
	/// </returns>
	public QueryHint Hint
	{
		get
		{
			return QueryProperties.Hint;
		}
		set
		{
			QueryProperties.Hint = value;
		}
	}

	internal string Id
	{
		get
		{
			return QueryProperties.Id;
		}
		set
		{
			QueryProperties.Id = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public Guid SourceId
	{
		get
		{
			return QueryProperties.SourceId;
		}
		set
		{
			QueryProperties.SourceId = value;
		}
	}

	public short Priority
	{
		get
		{
			return QueryProperties.Priority;
		}
		set
		{
			QueryProperties.Priority = value;
		}
	}

	internal Guid IntentQueryId
	{
		get
		{
			return QueryProperties.IntentQueryId;
		}
		set
		{
			QueryProperties.IntentQueryId = value;
		}
	}

	internal string Sid
	{
		get
		{
			return QueryProperties.Sid;
		}
		set
		{
			QueryProperties.Sid = value;
		}
	}

	internal int WcfTimeout
	{
		get
		{
			return QueryProperties.WcfTimeout;
		}
		set
		{
			QueryProperties.WcfTimeout = value;
		}
	}

	internal AlertInfo AlertInfo
	{
		get
		{
			return QueryProperties.AlertInfo;
		}
		set
		{
			QueryProperties.AlertInfo = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public string ResultsUrl
	{
		get
		{
			return QueryProperties.ResultsUrl;
		}
		set
		{
			QueryProperties.ResultsUrl = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public string QueryTag
	{
		get
		{
			return QueryProperties.QueryTag;
		}
		set
		{
			QueryProperties.QueryTag = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public string SafeQueryPropertiesTemplateUrl { get; set; }

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool IgnoreSafeQueryPropertiesTemplateUrl
	{
		get
		{
			return ignoreSafeQueryPropertiesTemplateUrl;
		}
		set
		{
			ignoreSafeQueryPropertiesTemplateUrl = value;
		}
	}

	internal bool IsCacheAble
	{
		get
		{
			bool result = false;
			if (QueryProperties != null && QueryProperties.ContainsKey("TryCache") && (IsAnonymousAccess || IsAuthenticatedAndCacheAble))
			{
				try
				{
					result = (bool)QueryProperties["TryCache"];
				}
				catch (InvalidCastException)
				{
					ULS.SendTraceTag(2122658u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "IsCacheAble property has a non-boolean value hence defaulting to false.");
				}
			}
			return result;
		}
	}

	internal static bool IsAnonymousAccess
	{
		get
		{
			bool result = true;
			IPrincipal currentPrincipal = Thread.CurrentPrincipal;
			if (currentPrincipal != null && currentPrincipal.Identity != null)
			{
				WindowsIdentity windowsIdentity = currentPrincipal.Identity as WindowsIdentity;
				IClaimsIdentity claimsIdentity = currentPrincipal.Identity as IClaimsIdentity;
				if (windowsIdentity != null)
				{
					result = windowsIdentity.IsAnonymous;
				}
				if (claimsIdentity != null)
				{
					result = !claimsIdentity.IsAuthenticated;
				}
			}
			return result;
		}
	}

	internal bool IsCBSRestrictToGroupsEnabled => GetFlightingSnapshot()?.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.CBSRestrictToGroups, new KeyValuePair<string, string>[0]).Enabled ?? false;

	internal bool IsAuthenticatedAndCacheAble
	{
		get
		{
			if (!IsCBSRestrictToGroupsEnabled || IsAnonymousAccess || QueryProperties == null || _CurrentContext.Site == null || _CurrentContext.Site.WebApplication == null || !_CurrentContext.Site.WebApplication.UseClaimsAuthentication)
			{
				return false;
			}
			object value = null;
			if (!QueryProperties.TryGetValue("RestrictToGroups", out value))
			{
				return false;
			}
			string text = value as string;
			if (string.IsNullOrWhiteSpace(text))
			{
				return false;
			}
			SPClaim sPClaim = null;
			try
			{
				sPClaim = SPClaimProviderManager.Local.DecodeClaim(text);
			}
			catch (ArgumentNullException)
			{
			}
			catch (ArgumentException)
			{
			}
			catch (InvalidOperationException ex3)
			{
				ULS.SendTraceTag(4536479u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Unexpected, "Query.ExecuteQuery - invalid operation exception while decoding {0}: {1}", text, ex3.ToString());
			}
			if (sPClaim == null)
			{
				ULS.SendTraceTag(4536480u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Unexpected, "Query.ExecuteQuery - unable to decode claim: {0}", text);
				return false;
			}
			if (DoesCurrentPrincipalHaveClaim(sPClaim))
			{
				ULS.SendTraceTag(4477395u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Medium, "Query.ExecuteQuery - {0} is authenticated and in RestrictToGroups {1}", Thread.CurrentPrincipal.Identity.Name, sPClaim);
				return true;
			}
			ULS.SendTraceTag(4477396u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Medium, "Query.ExecuteQuery - {0} is authenticated but not in RestrictToGroups {1}", Thread.CurrentPrincipal.Identity.Name, sPClaim);
			return false;
		}
	}

	internal static Microsoft.Office.Server.Search.Query.ISearchResultsCache GetSearchQueryResultsCache => searchQueryResultsCache;

	/// <summary>Represents the client side cookie used for paging through the search results. </summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Query.PagingCookie" />
	/// .</returns>
	public PagingCookie PagingCookie
	{
		get
		{
			return QueryProperties.PagingCookie;
		}
		set
		{
			QueryProperties.PagingCookie = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool ShowPeopleNameSuggestions
	{
		get
		{
			return QueryProperties.ShowPeopleNameSuggestions;
		}
		set
		{
			QueryProperties.ShowPeopleNameSuggestions = value;
		}
	}

	protected void SetDefaults()
	{
		QueryProperties = CreateQueryProperties();
		if (SPContext.Current != null && SPContext.Current.Site != null)
		{
			SetWeb(SPContext.Current.Web);
			SetCurrentSPContext();
		}
		QueryProperties.IsUserAdmin = SPFarm.Local.CurrentUserIsAdministrator();
	}

	protected void SetConfigurableDefaults()
	{
		QueryProperties.SetConfigurableDefaults(QueryProxy);
	}

	internal abstract QueryProperties CreateQueryProperties();

	internal abstract ISearchQueryServiceApplication CreateQueryProxy(string Application);

	internal virtual ISearchQueryServiceApplication CreateQueryProxy(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		SPServiceContext context = SPServiceContext.GetContext(site);
		return CreateQueryProxy(context);
	}

	internal virtual ISearchQueryServiceApplication CreateQueryProxy(SPContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		SPServiceContext context2 = SPServiceContext.GetContext(context.Site);
		return CreateQueryProxy(context2);
	}

	internal virtual void PreQueryExecute()
	{
		if (QueryProperties.ContractVersion == null)
		{
			QueryProperties.ContractVersion = QueryProperties.CurrentContractVersion;
		}
		QueryProperties.OptimizePropertySerialization();
		if (_Context != null)
		{
			QueryProperties.PartitionId = GetPartitionId((SearchServiceApplicationProxy)_QueryProxy, _Context.Site);
		}
		if (!QueryProperties.ValidateClientType())
		{
			ULS.SendTraceTag(2446413u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Invalid client type {0}; setting client type to Unknown", ClientType);
			ClientType = QueryLogClientType.Unknown.ToString();
		}
	}

	internal ISearchQueryServiceApplication CreateQueryProxy(ServerContext Context)
	{
		if (Context == null)
		{
			throw new ArgumentNullException("Context");
		}
		return CreateQueryProxy(Context.ServiceContext);
	}

	internal ISearchQueryServiceApplication CreateQueryProxy(SPServiceContext ServiceContext)
	{
		if (Properties != null && Properties.ContainsKey("ServiceFilter"))
		{
			return Microsoft.Office.Server.Search.Administration.SearchServiceApplicationProxyFilter.GetProxy(ServiceContext, Properties["ServiceFilter"] as string);
		}
		return SearchServiceApplicationProxy.GetProxy(ServiceContext);
	}

	private ISearchQueryServiceApplication FilterQueryProxy()
	{
		if (!_ProxyFiltered && Properties != null && Properties.ContainsKey("ServiceFilter"))
		{
			_QueryProxy = Microsoft.Office.Server.Search.Administration.SearchServiceApplicationProxyFilter.GetProxy(SPServiceContext.GetContext(_Context.Site), Properties["ServiceFilter"] as string);
			_ProxyFiltered = true;
		}
		return _QueryProxy;
	}

	internal virtual void SetQueryAuditData()
	{
		AuditEvent(null);
	}

	internal void AuditEvent(string constraint)
	{
		if (_Context == null || _Context.Site == null)
		{
			return;
		}
		SPAudit audit = _Context.Site.Audit;
		audit.UseAuditFlagCache = true;
		if ((audit.AuditFlags & SPAuditMaskType.Search) == 0)
		{
			return;
		}
		try
		{
			audit.WriteAuditEvent(SPAuditEventType.Search, null, $"query='{QueryProperties.QueryText}';constraint='{(string.IsNullOrEmpty(constraint) ? string.Empty : constraint)}'");
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(5579782u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Writing audit event failed with exception message '{0}'", ex.Message);
		}
	}

	internal void SetSPContext(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		_Context = SPContext.GetContext(web);
	}

	internal void SetCurrentSPContext()
	{
		_CurrentContext = SPContext.Current;
	}

	internal void SetWeb(SPWeb web)
	{
		SetWeb(web, shouldDispose: false);
	}

	internal SPWeb GetWeb()
	{
		return _Web;
	}

	internal void SetWeb(SPWeb web, bool shouldDispose)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		bool flag = true;
		if (_Web != null && _Web.Language != UILanguage && UILanguage != 0)
		{
			flag = false;
		}
		DisposeWeb();
		_ShouldDisposeWeb = shouldDispose;
		_ShouldDisposeSite = shouldDispose;
		_Web = web;
		if (_Context == null)
		{
			SetSPContext(web);
		}
		QueryProperties queryProperties = QueryProperties;
		queryProperties.WebId = web.ID;
		queryProperties.SiteId = _Context.Site.ID;
		queryProperties.WebTemplate = web.WebTemplate;
		if (web.Site.RootWeb.DoesUserHavePermissions(SPBasePermissions.Open))
		{
			queryProperties.RootWebTemplate = web.Site.RootWeb.WebTemplate;
		}
		if (flag)
		{
			queryProperties.UILanguage = (int)web.Language;
		}
		queryProperties.FarmId = SearchObjectOwner.LocalSPFarmId;
		QueryProperties.UrlZone = SPUrlZone.Default;
		SPAlternateUrl sPAlternateUrl = SPAlternateUrl.Lookup(new Uri(web.Url));
		if (sPAlternateUrl != null)
		{
			QueryProperties.UrlZone = sPAlternateUrl.UrlZone;
		}
		SearchServiceApplicationProxy searchServiceApplicationProxy = QueryProxy as SearchServiceApplicationProxy;
		if (searchServiceApplicationProxy != null)
		{
			QueryProperties.PartitionId = GetPartitionId(searchServiceApplicationProxy, _Context.Site);
			QueryProperties.MergeWithDefaultPartition = searchServiceApplicationProxy.MergeWithDefaultPartition;
		}
		else
		{
			QueryProperties.PartitionId = GetPartitionId(_Context.Site);
		}
		LookupUserLicensedForEnterpriseSearch(web);
		LookupUserLicensedForMySites(web);
	}

	private void LookupUserLicensedForEntity(SPWeb web, string licensableEntity, string queryProperty)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (web.Site != null && web.Site.WebApplication != null)
		{
			bool flag = web.Site.WebApplication.IsUserLicensedForEntity(licensableEntity);
			QueryProperties[queryProperty] = flag;
			ULS.SendTraceTag(3007005u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "User is licensed for {0}: {1}", licensableEntity, flag);
		}
		else
		{
			QueryProperties[queryProperty] = null;
			ULS.SendTraceTag(3007006u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Unable to determine if User is licensed for {0} because {1} for web with ID {2} at {3}", licensableEntity, (web.Site == null) ? "web.Site = null" : "web.Site.WebApplication = null.", web.ID.ToString(), web.Url);
		}
	}

	private void LookupUserLicensedForEnterpriseSearch(SPWeb web)
	{
		LookupUserLicensedForEntity(web, "EntSearch", "_IsEntSearchLicensed");
	}

	private void LookupUserLicensedForMySites(SPWeb web)
	{
		LookupUserLicensedForEntity(web, "MySites", "_IsMySitesLicensed");
	}

	internal static Guid GetPartitionId(SearchServiceApplicationProxy proxy, SPSite site)
	{
		if (SPServiceApplicationProxyUtilities.GetPartitionOptions(proxy) == SPPartitionOptions.UnPartitioned)
		{
			return Guid.Empty;
		}
		return GetPartitionId(site);
	}

	internal static Guid GetPartitionId(SPSite site)
	{
		if (site.SiteSubscription != null && site.SiteSubscription.Id.Id != Guid.Empty)
		{
			return site.SiteSubscription.Id.Id;
		}
		return SPServiceApplicationUtilities.DefaultPartitionId;
	}

	internal void DisposeWeb()
	{
		if (_ShouldDisposeWeb && _Web != null)
		{
			SPSite site = _Web.Site;
			_Web.Close();
			if (site != null && _ShouldDisposeSite)
			{
				site.Close();
			}
			_ShouldDisposeWeb = false;
		}
		_Web = null;
	}

	internal virtual void LogQueryDataForSuggestions(StringCollection suggestions)
	{
		LogQueryDataCommon();
		QueryInfo.Definitions = false;
		QueryInfo.DidYouMeanReturned = false;
		QueryInfo.DidYouMean = string.Empty;
		QueryInfo.NumBestBets = 0;
		QueryInfo.NumHighConfidenceResults = 0;
		if (suggestions == null)
		{
			QueryInfo.NumResults = 0L;
			QueryInfo.TotalResults = 0L;
		}
		else
		{
			QueryInfo.NumResults = suggestions.Count;
			QueryInfo.TotalResults = suggestions.Count;
		}
	}

	internal virtual void LogQueryData(ResultTableCollection ResultsCollection)
	{
		LogQueryDataCommon();
		if (ResultsCollection == null)
		{
			QueryInfo.Definitions = false;
			QueryInfo.DidYouMeanReturned = false;
			QueryInfo.DidYouMean = string.Empty;
			QueryInfo.NumBestBets = 0;
			QueryInfo.NumHighConfidenceResults = 0;
			QueryInfo.NumResults = 0L;
			QueryInfo.TotalResults = 0L;
			return;
		}
		QueryInfo.Definitions = ResultsCollection.Definition != null && ResultsCollection.Definition.Length > 0;
		QueryInfo.DidYouMeanReturned = !string.IsNullOrEmpty(ResultsCollection.SpellingSuggestion);
		QueryInfo.DidYouMean = ResultsCollection.SpellingSuggestion;
		ResultTable resultTable = ResultsCollection.Filter("TableType", ResultType.SpecialTermResults).FirstOrDefault();
		QueryInfo.NumBestBets = resultTable?.RowCount ?? 0;
		ResultTable resultTable2 = ResultsCollection.Filter("TableType", ResultType.HighConfidenceResults).FirstOrDefault();
		QueryInfo.NumHighConfidenceResults = resultTable2?.RowCount ?? 0;
		ResultTable resultTable3 = ResultsCollection.Filter("TableType", ResultType.RelevantResults).FirstOrDefault();
		if (resultTable3 != null)
		{
			QueryInfo.NumResults = resultTable3.RowCount;
			QueryInfo.TotalResults = resultTable3.TotalRows;
		}
		else
		{
			QueryInfo.NumResults = 0L;
			QueryInfo.TotalResults = 0L;
		}
	}

	private void LogQueryDataCommon()
	{
		QueryInfo.LogType = QueryLogType.Query;
		QueryInfo.AdvancedSearch = false;
		QueryInfo.ItemsPerPage = QueryProperties.RowLimit;
		QueryInfo.QueryCulture = ((QueryProperties.Culture == null) ? "en-us" : QueryProperties.Culture.Name);
		QueryInfo.QueryGuid = Guid.NewGuid().ToString();
		QueryInfo.QueryServer = "N/A";
		QueryInfo.QueryString = QueryProperties.QueryText;
		QueryInfo.SearchTime = DateTime.Now;
		QueryInfo.ClickTime = DateTime.Now;
		QueryInfo.SiteGuid = ((Site != null) ? Site.ID.ToString() : string.Empty);
		QueryInfo.TenantId = QueryProperties.PartitionId;
		QueryInfo.UserName = Thread.CurrentPrincipal.Identity.Name;
		QueryInfo.StartItem = StartRow + 1;
		HttpContext current = HttpContext.Current;
		if (string.IsNullOrEmpty(QueryInfo.SessionId))
		{
			QueryInfo.SessionId = Guid.NewGuid().ToString();
		}
		if (current != null)
		{
			QueryInfo.ReferrerUrl = ((current.Request.UrlReferrer != null) ? current.Request.UrlReferrer.GetLeftPart(UriPartial.Path) : string.Empty);
			QueryInfo.ResultsUrl = ((SPAlternateUrl.ContextUri != null) ? SPAlternateUrl.ContextUri.ToString() : string.Empty);
		}
	}

	private void TranslateInternalToBackwardCompatibleExceptions(ResultTableCollection results)
	{
		if (results == null || results.InternalQueryErrors == null || results.InternalQueryErrors.Count == 0)
		{
			return;
		}
		results.QueryErrors = new Dictionary<string, Exception>();
		foreach (KeyValuePair<string, SearchServiceApplicationFault> internalQueryError in results.InternalQueryErrors)
		{
			Exception backwardCompatibleException = Microsoft.Office.Server.Search.Query.ExceptionUtilities.GetBackwardCompatibleException(internalQueryError.Value);
			if (backwardCompatibleException != null)
			{
				results.QueryErrors[internalQueryError.Key] = backwardCompatibleException;
			}
		}
	}

	internal void CorrelationStart()
	{
		if (_CorrelationInitialized)
		{
			ULS.SendTraceTag(1718040950u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Query::CorrelationStart _CorrelationInitialized is true. So correlation already started");
			return;
		}
		Guid guid = ULS.CorrelationGet();
		if (guid != Guid.Empty)
		{
			ULS.SendTraceTag(1718040951u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Query::CorrelationStart _CorrelationInitialized is false. ULS indicates that correlation already started. Do not start a new correlation");
			return;
		}
		Guid guid2 = Guid.NewGuid();
		ULS.SendTraceTag(1718040952u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Query::CorrelationStart ULS.CorrelationGet() is null or Guid.Empty. So starting a new correlation {0}", guid2.ToString());
		ULS.CorrelationStart(guid2);
		_CorrelationInitialized = true;
	}

	internal void CorrelationEnd()
	{
		if (_CorrelationInitialized)
		{
			ULS.SendTraceTag(1718040953u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Query::CorrelationEnd Ending correlation");
			ULS.CorrelationEnd();
			_CorrelationInitialized = false;
		}
	}

	internal Query()
	{
	}

	[Obsolete]
	internal Query(string Application)
	{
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
		SearchServiceApplicationProxy searchServiceApplicationProxy = value.ApplicationProxies.GetValue<SearchServiceApplicationProxy>(Application);
		if (searchServiceApplicationProxy == null)
		{
			SPServiceContext context = SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, SPSiteSubscriptionIdentifier.Default);
			searchServiceApplicationProxy = context.GetDefaultProxy(typeof(SearchServiceApplicationProxy)) as SearchServiceApplicationProxy;
		}
		if (searchServiceApplicationProxy == null)
		{
			throw new SearchServiceNotFoundException();
		}
		QueryProxy = searchServiceApplicationProxy;
		SetDefaults();
		SetConfigurableDefaults();
	}

	/// <summary>Initializes a new instance of the Query class, based on the specified site.
	/// </summary>
	/// <param name="site"></param>
	public Query(SPSite siteCollection)
	{
		SPWeb sPWeb = siteCollection.OpenWeb();
		SetSPContext(sPWeb);
		QueryProxy = CreateQueryProxy(_Context);
		SetDefaults();
		SetWeb(sPWeb, shouldDispose: true);
		_ShouldDisposeSite = false;
		UrlZone = _Context.Site.Zone;
		SetConfigurableDefaults();
	}

	public Query(SPWeb web)
	{
		using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.UseRemoteAPIs))
		{
			if (web == null && SPContext.Current != null)
			{
				web = SPContext.Current.Web;
			}
			if (web == null)
			{
				throw new ArgumentNullException("web");
			}
			SetSPContext(web);
			QueryProxy = CreateQueryProxy(_Context);
			SetDefaults();
			SetWeb(web);
			UrlZone = _Context.Site.Zone;
			SetConfigurableDefaults();
		}
	}

	/// <summary>Initializes a new instance of the Query class, based on the specified Shared Services Provider context.
	/// </summary>
	/// <param name="context"></param>
	public Query(ServerContext context)
	{
		QueryProxy = CreateQueryProxy(context);
		SetDefaults();
		SetConfigurableDefaults();
	}

	/// <summary>Initializes a new instance of the Query class based on the specified Search Service application proxy.</summary>
	/// <param name="Proxy"></param>
	public Query(SearchServiceApplicationProxy Proxy)
	{
		if (Proxy == null)
		{
			throw new ArgumentNullException("Proxy");
		}
		QueryProxy = Proxy;
		SetDefaults();
		SetConfigurableDefaults();
	}

	internal Query(SearchServiceApplication application)
	{
		if (application == null)
		{
			throw new ArgumentNullException("application");
		}
		QueryProxy = application;
		SetDefaults();
		SetConfigurableDefaults();
	}

	internal virtual void SerializeQuery(XmlTextWriter xmlWriter)
	{
		xmlWriter.WriteStartElement("Query");
		xmlWriter.WriteAttributeString("Culture", QueryProperties.Culture.Name);
		xmlWriter.WriteAttributeString("EnableStemming", Convert.ToString(QueryProperties.EnableStemming, CultureInfo.InvariantCulture));
		xmlWriter.WriteAttributeString("EnablePhonetic", Convert.ToString(QueryProperties.EnablePhonetic, CultureInfo.InvariantCulture));
		xmlWriter.WriteAttributeString("EnableNicknames", Convert.ToString(QueryProperties.EnableNicknames, CultureInfo.InvariantCulture));
		xmlWriter.WriteAttributeString("IgnoreAllNoiseQuery", Convert.ToString(QueryProperties.IgnoreAllNoiseQuery, CultureInfo.InvariantCulture));
		xmlWriter.WriteAttributeString("SummaryLength", Convert.ToString(QueryProperties.SummaryLength, NumberFormatInfo.InvariantInfo));
		xmlWriter.WriteAttributeString("MaxSnippetLength", Convert.ToString(QueryProperties.MaxSnippetLength, NumberFormatInfo.InvariantInfo));
		xmlWriter.WriteAttributeString("DesiredSnippetLength", Convert.ToString(QueryProperties.DesiredSnippetLength, NumberFormatInfo.InvariantInfo));
		xmlWriter.WriteAttributeString("KeywordInclusion", Convert.ToString((int)QueryProperties.KeywordInclusion, CultureInfo.InvariantCulture));
		xmlWriter.WriteAttributeString("QueryText", QueryProperties.QueryText);
		xmlWriter.WriteAttributeString("QueryTemplate", QueryProperties.QueryTemplate);
		xmlWriter.WriteAttributeString("TrimDuplicates", Convert.ToString(QueryProperties.TrimDuplicates, CultureInfo.InvariantCulture));
		xmlWriter.WriteAttributeString("Site", (_Context != null && _Context.Site != null) ? _Context.Site.ID.ToString() : "");
		xmlWriter.WriteAttributeString("Web", (_Web != null) ? _Web.ID.ToString() : "");
	}

	internal virtual void DeserializeQuery(XmlTextReader xmlReader)
	{
		string text = xmlReader.GetAttribute("Culture");
		if (string.IsNullOrEmpty(text))
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "Culture");
			text = string.Empty;
		}
		QueryProperties.Culture = CultureInfo.CreateSpecificCulture(text);
		string attribute = xmlReader.GetAttribute("EnableStemming");
		if (string.IsNullOrEmpty(attribute))
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "EnableStemming");
			QueryProperties.EnableStemming = true;
		}
		else
		{
			QueryProperties.EnableStemming = Convert.ToBoolean(attribute, CultureInfo.InvariantCulture);
		}
		string attribute2 = xmlReader.GetAttribute("EnablePhonetic");
		if (string.IsNullOrEmpty(attribute2))
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "EnablePhonetic");
			QueryProperties.EnablePhonetic = false;
		}
		else
		{
			QueryProperties.EnablePhonetic = Convert.ToBoolean(attribute2, CultureInfo.InvariantCulture);
		}
		string attribute3 = xmlReader.GetAttribute("EnableNicknames");
		if (string.IsNullOrEmpty(attribute3))
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "EnableNicknames");
			QueryProperties.EnableNicknames = false;
		}
		else
		{
			QueryProperties.EnableNicknames = Convert.ToBoolean(attribute3, CultureInfo.InvariantCulture);
		}
		string attribute4 = xmlReader.GetAttribute("IgnoreAllNoiseQuery");
		if (string.IsNullOrEmpty(attribute4))
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "IgnoreAllNoiseQuery");
			QueryProperties.IgnoreAllNoiseQuery = true;
		}
		else
		{
			QueryProperties.IgnoreAllNoiseQuery = Convert.ToBoolean(attribute4, CultureInfo.InvariantCulture);
		}
		string attribute5 = xmlReader.GetAttribute("SummaryLength");
		if (string.IsNullOrEmpty(attribute5))
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "SummaryLength");
			QueryProperties.SummaryLength = 180;
		}
		else
		{
			QueryProperties.SummaryLength = Convert.ToInt32(attribute5, CultureInfo.InvariantCulture);
		}
		string attribute6 = xmlReader.GetAttribute("MaxSnippetLength");
		if (string.IsNullOrEmpty(attribute6))
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "MaxSnippetLength");
			QueryProperties.MaxSnippetLength = 180;
		}
		else
		{
			QueryProperties.DesiredSnippetLength = Convert.ToInt32(attribute6, CultureInfo.InvariantCulture);
		}
		string attribute7 = xmlReader.GetAttribute("DesiredSnippetLength");
		if (string.IsNullOrEmpty(attribute7))
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "DesiredSnippetLength");
			QueryProperties.DesiredSnippetLength = 90;
		}
		else
		{
			QueryProperties.DesiredSnippetLength = Convert.ToInt32(attribute7, CultureInfo.InvariantCulture);
		}
		string attribute8 = xmlReader.GetAttribute("KeywordInclusion");
		if (string.IsNullOrEmpty(attribute8))
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "KeywordInclusion");
			int keywordInclusion = (int)Microsoft.Office.Server.Search.Query.Configuration.KeywordInclusion;
			QueryProperties.KeywordInclusion = (KeywordInclusion)keywordInclusion;
		}
		else
		{
			QueryProperties.KeywordInclusion = (KeywordInclusion)Convert.ToInt32(attribute8, CultureInfo.InvariantCulture);
		}
		QueryProperties.QueryTemplate = xmlReader.GetAttribute("QueryTemplate");
		QueryProperties.QueryText = xmlReader.GetAttribute("QueryText");
		if (string.IsNullOrEmpty(QueryProperties.QueryText))
		{
			if (string.IsNullOrEmpty(QueryProperties.QueryTemplate))
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.High, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "QueryText");
			}
			else
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "QueryText");
			}
		}
		string attribute9 = xmlReader.GetAttribute("TrimDuplicates");
		if (string.IsNullOrEmpty(attribute9))
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "TrimDuplicates");
			QueryProperties.TrimDuplicates = true;
		}
		else
		{
			QueryProperties.TrimDuplicates = Convert.ToBoolean(attribute9);
		}
		string attribute10 = xmlReader.GetAttribute("Site");
		string attribute11 = xmlReader.GetAttribute("Web");
		if (!string.IsNullOrEmpty(attribute10) && !string.IsNullOrEmpty(attribute11))
		{
			Guid guid = new Guid(attribute11);
			Guid guid2 = new Guid(attribute10);
			if (guid != Guid.Empty && guid2 != Guid.Empty)
			{
				SPWeb sPWeb = new SPSite(guid2, UrlZone).OpenWeb(guid);
				SetSPContext(sPWeb);
				SetWeb(sPWeb, shouldDispose: true);
			}
		}
	}

	internal static TimeSpan? GetQueryWcfTimeout(int timeoutInMilliseconds, int wcfTimeoutInMilliseconds)
	{
		if (timeoutInMilliseconds == 0)
		{
			return TimeSpan.MaxValue;
		}
		if (wcfTimeoutInMilliseconds != 120000)
		{
			return new TimeSpan(0, 0, 0, 0, wcfTimeoutInMilliseconds);
		}
		if (timeoutInMilliseconds > 120000)
		{
			return new TimeSpan(0, 0, 0, 0, timeoutInMilliseconds);
		}
		return null;
	}

	/// <summary>Executes the search query.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Query.ResultTableCollection" /> object.</returns>
	[Obsolete("Use SearchExecutor.ExecuteQuery instead")]
	public virtual ResultTableCollection Execute()
	{
		if (string.IsNullOrEmpty(Id))
		{
			Id = Guid.NewGuid().ToString();
		}
		QueryProperties.EnableQueryRules = false;
		QueryProperties.ProcessBestBets = (QueryProperties.ResultTypes & ResultType.SpecialTermResults) != 0;
		QueryProperties.ContractVersion = Microsoft.Office.Server.Search.Utilities.SPSearchUtility.O14Point5ContractVersion;
		ResultTableCollection resultTableCollection = ExecuteQuery();
		DoPostQueryResultProcessing(resultTableCollection);
		resultTableCollection.O14BackwardsCompatibleMode = true;
		resultTableCollection.RequestedTypes = ResultTypes;
		return resultTableCollection;
	}

	internal string GetFarmId()
	{
		Guid guid = Guid.Empty;
		SPFarm local = SPFarm.Local;
		if (local != null)
		{
			guid = local.Id;
		}
		return guid.ToString();
	}

	internal string GetCurrentTenantId()
	{
		Guid guid = Guid.Empty;
		if (_CurrentContext != null && _CurrentContext.SiteSubscription != null && _CurrentContext.SiteSubscription.Id != null)
		{
			guid = _CurrentContext.SiteSubscription.Id.Id;
		}
		return guid.ToString();
	}

	internal VariantConfigurationSnapshot GetFlightingSnapshot()
	{
		if (_snapshot != null)
		{
			return _snapshot;
		}
		try
		{
			_snapshot = VariantConfiguration.GetNewSnapshot(new KeyValuePair<string, string>("farm", GetFarmId()), new KeyValuePair<string, string>("tenant", GetCurrentTenantId()));
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4477393u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Unexpected, "Query.GetFlightingSnapshot - unexpected error: {0}", ex.ToString());
		}
		return _snapshot;
	}

	internal static bool DoesCurrentPrincipalHaveClaim(SPClaim desiredClaim)
	{
		if (desiredClaim == null)
		{
			throw new ArgumentNullException("desiredClaim");
		}
		if (Thread.CurrentPrincipal is IClaimsPrincipal claimsPrincipal)
		{
			foreach (IClaimsIdentity identity in claimsPrincipal.Identities)
			{
				foreach (Claim claim in identity.Claims)
				{
					if (claim.Value.Equals(desiredClaim.Value, StringComparison.OrdinalIgnoreCase) && claim.ClaimType.Equals(desiredClaim.ClaimType, StringComparison.OrdinalIgnoreCase) && claim.OriginalIssuer.Equals(desiredClaim.OriginalIssuer, StringComparison.OrdinalIgnoreCase))
					{
						return true;
					}
				}
			}
		}
		return false;
	}

	internal static void SetSearchQueryResultsCache(SPWebApplication webApp)
	{
		if (GetSearchQueryResultsCache == null)
		{
			searchQueryResultsCache = Microsoft.Office.Server.Search.Query.CacheResultsFactory.GetSearchResultsCache(webApp);
		}
	}

	internal void PreQueryAppendProperties()
	{
		try
		{
			List<string> catalogPropertiesToRetrieve = CatalogUrlRewriter.GetCatalogPropertiesToRetrieve(_CurrentContext);
			if (catalogPropertiesToRetrieve == null || !QueryProperties.ContainsKey("SelectProperties"))
			{
				return;
			}
			StringCollection stringCollection = (StringCollection)QueryProperties["SelectProperties"];
			HashSet<string> hashSet = new HashSet<string>(stringCollection.OfType<string>(), StringComparer.OrdinalIgnoreCase);
			foreach (string item in catalogPropertiesToRetrieve)
			{
				if (!hashSet.Contains(item))
				{
					stringCollection.Add(item);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2232405u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Query.ExecuteQuery - Failed to fetch extra properties for catalog connections. {0}", ex.ToString());
		}
	}

	internal ResultTableCollection ExecuteQuery()
	{
		try
		{
			CorrelationStart();
			Microsoft.Office.Server.Search.AppModel.AppPermissionProvider.CheckQueryAsUserIgnoreAppPrincipal(this);
			QueryProperties.VerifySourceIdIsValidForLicenseContext();
			if (ClientType == "DiscoverySearch" && SPAuditLog.Enabled)
			{
				SharePointAuditRecord sharePointAuditRecord = new SharePointAuditRecord();
				sharePointAuditRecord.Operation = SharePointAuditOperation.eDiscoverySearchPerformed.ToString();
				SPAuditLog.WriteAudit(sharePointAuditRecord);
			}
			ResultTableCollection resultTableCollection = null;
			ISearchQueryServiceApplication queryProxy = QueryProxy;
			if (Culture != null)
			{
				ULS.SendTraceTag(120898u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Execute::Final query language is: {0}", Culture.LCID);
			}
			PreQueryAppendProperties();
			Microsoft.Office.Server.Search.Query.SearchResultsCacheWrapper searchResultsCacheWrapper = null;
			if (IsCacheAble && Site != null && Site.WebApplication != null)
			{
				SetSearchQueryResultsCache(Site.WebApplication);
				searchResultsCacheWrapper = new Microsoft.Office.Server.Search.Query.SearchResultsCacheWrapper(this, GetSearchQueryResultsCache);
				if (searchResultsCacheWrapper != null)
				{
					try
					{
						resultTableCollection = searchResultsCacheWrapper.Get();
					}
					catch (NotSupportedException)
					{
						ULS.SendTraceTag(8746320u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Unexpected, "Query.ExecuteQuery - Cache result not supported.");
						searchResultsCacheWrapper = null;
					}
					if (resultTableCollection != null)
					{
						ULS.SendTraceTag(1401370u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Medium, "Query.ExecuteQuery - Cache Hit - Results found in cache. ");
					}
				}
			}
			SearchServiceApplicationProxy searchServiceApplicationProxy = (SearchServiceApplicationProxy)queryProxy;
			string resultsUrl = ResultsUrl;
			if (string.IsNullOrEmpty(resultsUrl))
			{
				resultsUrl = QueryInfo.ResultsUrl;
			}
			try
			{
				ResultsUrl = (string.IsNullOrEmpty(resultsUrl) ? string.Empty : new Uri(resultsUrl).GetLeftPart(UriPartial.Path));
			}
			catch (UriFormatException ex2)
			{
				ULS.SendTraceTag(1884818u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Query.ExecuteQuery - ResultsUrl can not be logged since it is malformed: {0}", ex2.ToString());
				ResultsUrl = string.Empty;
			}
			QueryProperties.CorrelationId = ULS.CorrelationGet();
			using (new Microsoft.Office.Server.Search.Administration.DirectEndpointAddressBehavior(searchServiceApplicationProxy, DirectServiceEndpointUri))
			{
				if (searchResultsCacheWrapper == null || !searchResultsCacheWrapper.IsCached)
				{
					PreQueryExecute();
					SPServiceContext sPServiceContext = null;
					sPServiceContext = ((_Context != null) ? SPServiceContext.GetContext(_Context.Site) : SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, SPSiteSubscriptionIdentifier.Default));
					using (new SPServiceContextScope(sPServiceContext))
					{
						resultTableCollection = queryProxy.Execute(QueryProperties);
						if (IsCacheAble && searchResultsCacheWrapper != null && !searchResultsCacheWrapper.IsException)
						{
							searchResultsCacheWrapper.Put(resultTableCollection);
						}
					}
				}
				if (searchResultsCacheWrapper != null)
				{
					resultTableCollection.Properties["IsCached"] = searchResultsCacheWrapper.IsCached;
					if (IsCacheAble && !searchResultsCacheWrapper.IsCached)
					{
						ULS.SendTraceTag(2434964u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Medium, "Query::ExecuteQuery : IsCached == false even though the query is CacheAble. It might mean first hit or issues with Distributed Cache.");
					}
				}
			}
			using (StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture))
			{
				using XmlTextWriter xmlWriter = new XmlTextWriter(stringWriter);
				SerializeQuery(xmlWriter);
				resultTableCollection.Properties["SerializedQuery"] = stringWriter.ToString();
			}
			TranslateInternalToBackwardCompatibleExceptions(resultTableCollection);
			SearchServiceApplication.ReportQueryTags(searchServiceApplicationProxy.Id, QueryProperties, "Proxy");
			string text = QueryProperties.QueryText;
			if (QueryProperties is KeywordQueryProperties keywordQueryProperties)
			{
				text += (string.IsNullOrEmpty(keywordQueryProperties.HiddenConstraints) ? "" : $" HiddenConstraints:{keywordQueryProperties.HiddenConstraints}");
				text += (string.IsNullOrEmpty(keywordQueryProperties.QueryTemplate) ? "" : $"QueryTemplate:{keywordQueryProperties.QueryTemplate}");
			}
			ULSEvent.eventOMQueryDone.Send(searchServiceApplicationProxy.Id.ToString(), ULS.CorrelationGet().ToString(), (text.Length > 2048) ? text.Substring(0, 2048) : text, resultTableCollection.ElapsedTime, resultTableCollection.IMSProxyTime, resultTableCollection.QueryProcessingTime, resultTableCollection.QueryMachine, RowLimit);
			LogQueryData(resultTableCollection);
			return resultTableCollection;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(4477397u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "ExecuteQuery: Failed with exception: {0}", ex3.ToString());
			throw;
		}
		finally
		{
			if (QueryProperties != null)
			{
				QueryProperties.SerializedPropertyBag = null;
			}
			CorrelationEnd();
		}
	}

	internal void DoPostQueryResultProcessing(ResultTableCollection results)
	{
		if (results != null && !QueryProperties.ContainsKey("DoNotOverwriteCatalogPath"))
		{
			try
			{
				bool replaceLinksWithinResults = QueryProperties.ContainsKey("UpdateLinksForCatalogItems") && (bool)QueryProperties["UpdateLinksForCatalogItems"];
				CatalogUrlRewriter.RewriteUrls(results, _CurrentContext, replaceLinksWithinResults);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2495169u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "DoPostQueryResultProcessing: RewriteUrls failed with exception: {0}", ex.ToString());
			}
		}
	}

	/// <summary>Returns information about managed properties.</summary>
	/// <returns>An array of <see cref="T:Microsoft.Office.Server.Search.Query.PropertyInformation" /> objects.</returns>
	public PropertyInformation[] GetProperties()
	{
		return QueryProxy.GetProperties(QueryProperties);
	}

	/// <summary>Returns information about search scopes.</summary>
	/// <returns>An array of <see cref="T:Microsoft.Office.Server.Search.Query.ScopeInformation" /> objects.</returns>
	public ScopeInformation[] GetScopes()
	{
		return QueryProxy.GetScopes(QueryProperties);
	}

	/// <summary>Returns a list of query suggestions matching the search terms typed in the search box. </summary>
	/// <returns>Returns 
	/// <see cref="T:System.Collections.Specialized.StringCollection" />
	/// .</returns>
	/// <param name="iNumberOfSuggestions"></param>
	/// <param name="fPreQuerySuggestions"></param>
	/// <param name="fHitHighlighting"></param>
	/// <param name="fCapitalizeFirstLetters"></param>
	public StringCollection GetQuerySuggestions(int iNumberOfSuggestions, bool fPreQuerySuggestions, bool fHitHighlighting, bool fCapitalizeFirstLetters)
	{
		if (Microsoft.Office.Server.Search.WebControls.SearchCommon.IsUserAnonymous)
		{
			return new StringCollection();
		}
		QuerySuggestionResults querySuggestionsWithResults = QueryProxy.GetQuerySuggestionsWithResults(QueryProperties, iNumberOfSuggestions, 0, fPreQuerySuggestions, fHitHighlighting, fCapitalizeFirstLetters, fPrefixMatchAllTerms: false);
		StringCollection stringCollection = new StringCollection();
		QuerySuggestionQuery[] queries = querySuggestionsWithResults.Queries;
		for (int i = 0; i < queries.Length; i++)
		{
			stringCollection.Add(queries[i].Query);
		}
		LogQueryDataForSuggestions(stringCollection);
		return stringCollection;
	}

	[ClientCallable]
	public QuerySuggestionResults GetQuerySuggestionsWithResults(int iNumberOfQuerySuggestions, int iNumberOfResultSuggestions, bool fPreQuerySuggestions, bool fHitHighlighting, bool fCapitalizeFirstLetters, bool fPrefixMatchAllTerms)
	{
		using (new SPMonitoredScope("Query.GetQuerySuggestionsWithResults"))
		{
			if (Microsoft.Office.Server.Search.WebControls.SearchCommon.IsUserAnonymous)
			{
				return new QuerySuggestionResults(new QuerySuggestionQuery[0], new PersonalResultSuggestion[0], new string[0]);
			}
			QuerySuggestionResults querySuggestionsWithResults = QueryProxy.GetQuerySuggestionsWithResults(QueryProperties, iNumberOfQuerySuggestions, iNumberOfResultSuggestions, fPreQuerySuggestions, fHitHighlighting, fCapitalizeFirstLetters, fPrefixMatchAllTerms);
			StringCollection stringCollection = new StringCollection();
			QuerySuggestionQuery[] queries = querySuggestionsWithResults.Queries;
			for (int i = 0; i < queries.Length; i++)
			{
				stringCollection.Add(queries[i].Query);
			}
			LogQueryDataForSuggestions(stringCollection);
			return querySuggestionsWithResults;
		}
	}

	[ClientCallable]
	public QueryAutoCompletionResults GetQueryCompletions(int numberOfCompletions, string selectedSources, int cursorPosition)
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx))
		{
			ULS.SendTraceTag(3678430u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.VerboseEx, "QueryCompletion: Properties={0}, numberOfCompletions={1}, selectedSources={2}, cursorPosition={3}", Properties, numberOfCompletions, selectedSources, cursorPosition);
		}
		using (new SPMonitoredScope("Query.GetQueryCompletions"))
		{
			if (Microsoft.Office.Server.Search.WebControls.SearchCommon.IsUserAnonymous)
			{
				return new QueryAutoCompletionResults(Enumerable.Empty<QueryAutoCompletion>(), Guid.Empty.ToString(), 0L);
			}
			return QueryProxy.GetQueryCompletions(QueryProperties, numberOfCompletions, selectedSources, cursorPosition);
		}
	}

	public string HighlightStringValue(string strValue, bool fLastTermByPrefix, bool fQuerySuggestions, out bool fHasHighLight)
	{
		HighlightedString highlightedString = (fQuerySuggestions ? QueryProxy.HighlightStringValueQuerySuggestions(QueryProperties, strValue, fLastTermByPrefix) : QueryProxy.HighlightStringValue(QueryProperties, strValue, fLastTermByPrefix));
		if (highlightedString.HighlightCount > 0)
		{
			fHasHighLight = true;
		}
		else
		{
			fHasHighLight = false;
		}
		return highlightedString.Value;
	}

	/// <summary>Disposes the instance of the Query class. </summary>
	public void Dispose()
	{
		DisposeWeb();
		if (QueryProxy != null && QueryProxy is QueryInternal queryInternal)
		{
			queryInternal.Dispose();
			QueryProxy = null;
		}
	}
}

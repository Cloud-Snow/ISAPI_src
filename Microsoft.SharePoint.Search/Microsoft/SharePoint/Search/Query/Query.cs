using System;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Search.Utilities;
using Microsoft.SharePoint.Search.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Provides the base class for executing search queries using the Search query object model. This class defines properties and methods that are shared by the <see cref="T:Microsoft.SharePoint.Search.Query.FullTextSqlQuery" /> and <see cref="T:Microsoft.SharePoint.Search.Query.KeywordQuery" /> classes.</summary>
[ClientCallableType(Name = "Query", ServerTypeId = "{506FBB38-B10C-4cb3-80A0-9003A85B56ED}", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class Query : IDisposable
{
	private QueryProperties _QueryProperties;

	private ISearchQueryServiceApplication _QueryProxy;

	private bool _CorrelationInitialized;

	private bool _ProxyFiltered;

	private SPWeb _Web;

	private SPContext _Context;

	private bool _ShouldDisposeWeb;

	private bool _ShouldDisposeSite;

	private SPContext _CurrentContext;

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

	public IPropertyCollection Properties => _QueryProperties;

	public StringCollection HitHighlightedProperties => _QueryProperties.HitHighlightedProperties;

	[ClientCallableProperty(Name = "HitHighlightedProperties", RequiredRight = ResourceRight.None)]
	public ClientStringCollection HitHighlightedProperties_Client => new ClientStringCollection(_QueryProperties.HitHighlightedProperties);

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
				throw new SrhdcNoInternalUrlException(innerException);
			}
		}
	}

	/// <summary>Gets or sets the authentication type for the query.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.SharePoint.Search.Query.QueryAuthenticationType" /> enumeration.</returns>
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

	/// <summary>Gets or sets the first row of information from the search results. </summary>
	/// <returns>A 32-bit integer that represents the index number of the row. The default value is 1.</returns>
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

	/// <summary>Gets or sets the maximum number of rows to be retrieved in the search results.</summary>
	/// <returns>A 32-bit integer that represents the maximum number of rows to be retrieved in the results of a search.</returns>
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
	/// <returns>A 32-bit integer representing the number of sentences. The default value is 3.</returns>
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
	/// <returns>A value from the <see cref="T:Microsoft.SharePoint.Search.Query.KeywordInclusion" /> enumeration.</returns>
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

	/// <summary>Gets or sets a value that specifies the search result type.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.SharePoint.Search.Query.ResultType" /> enumeration.</returns>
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

	/// <summary>Gets or sets a value that specifies xxx</summary>
	/// <returns>A value from the <see cref="T:Microsoft.SharePoint.Search.Query.QueryHint" /> enumeration.</returns>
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
		SPServiceInstance searchServiceInstance = site.SearchServiceInstance;
		if (searchServiceInstance == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.NoIndexerAssignedToContentDatabase));
		}
		SPSearchServiceInstance sPSearchServiceInstance = (SPSearchServiceInstance)searchServiceInstance;
		if (sPSearchServiceInstance == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.NoIndexerAssignedToContentDatabase));
		}
		string applicationName = sPSearchServiceInstance.ApplicationName;
		return CreateQueryProxy(applicationName);
	}

	internal virtual ISearchQueryServiceApplication CreateQueryProxy(SPContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		SPServiceInstance searchServiceInstance = context.Site.SearchServiceInstance;
		if (searchServiceInstance == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.NoIndexerAssignedToContentDatabase));
		}
		SPSearchServiceInstance sPSearchServiceInstance = (SPSearchServiceInstance)searchServiceInstance;
		if (sPSearchServiceInstance == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.NoIndexerAssignedToContentDatabase));
		}
		string applicationName = sPSearchServiceInstance.ApplicationName;
		return CreateQueryProxy(applicationName);
	}

	internal virtual void PreQueryExecute()
	{
		if (QueryProperties.ContractVersion == null)
		{
			QueryProperties.ContractVersion = QueryProperties.CurrentContractVersion;
		}
		QueryProperties.OptimizePropertySerialization();
	}

	private ISearchQueryServiceApplication FilterQueryProxy()
	{
		if (!_ProxyFiltered && Properties != null && Properties.ContainsKey("ServiceFilter"))
		{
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
		QueryProperties.UrlZone = SPUrlZone.Default;
		SPAlternateUrl sPAlternateUrl = SPAlternateUrl.Lookup(new Uri(web.Url));
		if (sPAlternateUrl != null)
		{
			QueryProperties.UrlZone = sPAlternateUrl.UrlZone;
		}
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

	public Query(string Application)
	{
		QueryProxy = CreateQueryProxy(Application);
		SetDefaults();
	}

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
			SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "Culture");
			text = string.Empty;
		}
		QueryProperties.Culture = CultureInfo.CreateSpecificCulture(text);
		string attribute = xmlReader.GetAttribute("EnableStemming");
		if (string.IsNullOrEmpty(attribute))
		{
			SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "EnableStemming");
			QueryProperties.EnableStemming = true;
		}
		else
		{
			QueryProperties.EnableStemming = Convert.ToBoolean(attribute, CultureInfo.InvariantCulture);
		}
		string attribute2 = xmlReader.GetAttribute("EnablePhonetic");
		if (string.IsNullOrEmpty(attribute2))
		{
			SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "EnablePhonetic");
			QueryProperties.EnablePhonetic = false;
		}
		else
		{
			QueryProperties.EnablePhonetic = Convert.ToBoolean(attribute2, CultureInfo.InvariantCulture);
		}
		string attribute3 = xmlReader.GetAttribute("EnableNicknames");
		if (string.IsNullOrEmpty(attribute3))
		{
			SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "EnableNicknames");
			QueryProperties.EnableNicknames = false;
		}
		else
		{
			QueryProperties.EnableNicknames = Convert.ToBoolean(attribute3, CultureInfo.InvariantCulture);
		}
		string attribute4 = xmlReader.GetAttribute("IgnoreAllNoiseQuery");
		if (string.IsNullOrEmpty(attribute4))
		{
			SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "IgnoreAllNoiseQuery");
			QueryProperties.IgnoreAllNoiseQuery = true;
		}
		else
		{
			QueryProperties.IgnoreAllNoiseQuery = Convert.ToBoolean(attribute4, CultureInfo.InvariantCulture);
		}
		string attribute5 = xmlReader.GetAttribute("SummaryLength");
		if (string.IsNullOrEmpty(attribute5))
		{
			SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "SummaryLength");
			QueryProperties.SummaryLength = 180;
		}
		else
		{
			QueryProperties.SummaryLength = Convert.ToInt32(attribute5, CultureInfo.InvariantCulture);
		}
		string attribute6 = xmlReader.GetAttribute("MaxSnippetLength");
		if (string.IsNullOrEmpty(attribute6))
		{
			SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "MaxSnippetLength");
			QueryProperties.MaxSnippetLength = 180;
		}
		else
		{
			QueryProperties.DesiredSnippetLength = Convert.ToInt32(attribute6, CultureInfo.InvariantCulture);
		}
		string attribute7 = xmlReader.GetAttribute("DesiredSnippetLength");
		if (string.IsNullOrEmpty(attribute7))
		{
			SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "DesiredSnippetLength");
			QueryProperties.DesiredSnippetLength = 90;
		}
		else
		{
			QueryProperties.DesiredSnippetLength = Convert.ToInt32(attribute7, CultureInfo.InvariantCulture);
		}
		string attribute8 = xmlReader.GetAttribute("KeywordInclusion");
		if (string.IsNullOrEmpty(attribute8))
		{
			SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "KeywordInclusion");
			int keywordInclusion = (int)Configuration.KeywordInclusion;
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
				SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.High, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "QueryText");
			}
			else
			{
				SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "QueryText");
			}
		}
		string attribute9 = xmlReader.GetAttribute("TrimDuplicates");
		if (string.IsNullOrEmpty(attribute9))
		{
			SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "TrimDuplicates");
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

	/// <summary>Executes the search query.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Search.Query.ResultTableCollection" /> object.</returns>
	[Obsolete("Use SearchExecutor.ExecuteQuery instead")]
	public virtual ResultTableCollection Execute()
	{
		if (string.IsNullOrEmpty(Id))
		{
			Id = Guid.NewGuid().ToString();
		}
		QueryProperties.EnableQueryRules = false;
		QueryProperties.ContractVersion = SPSearchUtility.O14Point5ContractVersion;
		ResultTableCollection resultTableCollection = ExecuteQuery();
		DoPostQueryResultProcessing(resultTableCollection);
		resultTableCollection.O14BackwardsCompatibleMode = true;
		resultTableCollection.RequestedTypes = ResultTypes;
		return resultTableCollection;
	}

	internal ResultTableCollection ExecuteQuery()
	{
		try
		{
			CorrelationStart();
			ResultTableCollection resultTableCollection = null;
			ISearchQueryServiceApplication queryProxy = QueryProxy;
			if (Culture != null)
			{
				ULS.SendTraceTag(120898u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Execute::Final query language is: {0}", Culture.LCID);
			}
			PreQueryExecute();
			SPServiceContext sPServiceContext = null;
			sPServiceContext = ((_Context != null) ? SPServiceContext.GetContext(_Context.Site) : SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, SPSiteSubscriptionIdentifier.Default));
			using (new SPServiceContextScope(sPServiceContext))
			{
				resultTableCollection = queryProxy.Execute(QueryProperties);
			}
			using (StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture))
			{
				using XmlTextWriter xmlWriter = new XmlTextWriter(stringWriter);
				SerializeQuery(xmlWriter);
				resultTableCollection.Properties["SerializedQuery"] = stringWriter.ToString();
			}
			return resultTableCollection;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4477397u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "ExecuteQuery: Failed with exception: {0}", ex.ToString());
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
	}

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

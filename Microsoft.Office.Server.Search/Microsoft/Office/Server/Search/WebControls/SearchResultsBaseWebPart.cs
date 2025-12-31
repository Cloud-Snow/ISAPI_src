using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using System.Xml.XPath;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Represents the base class for the federated results Web Parts.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ComVisible(false)]
[Designer(typeof(SPControlDesigner))]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:SearchResultsBaseWebPart")]
public abstract class SearchResultsBaseWebPart : DataFormWebPart, IDesignerEventAccessor
{
	private const string _XslHashCacheKey = "SearchResultsBaseXslHashCacheKey";

	private short _ResultsPerPage = 10;

	private int _CharactersInUrl = 90;

	private int _CharactersInSummary = 185;

	private bool _RemoveDuplicates = true;

	private bool _EnableStemming;

	private bool _EnablePhonetic;

	private bool _EnableNicknames;

	private bool _IgnoreNoise = true;

	private string _FixedQuery;

	private string _AppendedQuery;

	private bool _ShowMoreLink;

	private string _MoreLinkLabel = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRMoreResults);

	private string _MoreLinkUrl;

	private bool _UseLocationVisualisation = true;

	private string _PropertiesToRetrieve;

	private bool _ShowMessages;

	private bool _Initialized;

	private Microsoft.Office.Server.Search.WebControls.QueryReader _QReader;

	private bool _ShouldRender = true;

	private bool _IsQueryLoggingEnabled;

	private bool _IsQueryLoggingInitialized;

	private bool _IsQueryLoggingInitSuppressed;

	private QueryInfo _QueryInfo;

	internal Microsoft.Office.Server.Search.WebControls.QueryUIError _QueryError;

	private bool _ShouldLogQuery = true;

	private bool _IsWireSRBLinksSuppressed;

	private string _MaxCharactersExceededError = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_MaxCharactersExceeded_Error);

	internal string _DataSourceIsNullError = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_DataSourceNull_Error);

	internal string _DefaultIconAltText = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.QueryBase_ImageIconAlternateTextDocumentType_Label);

	internal string _NoQueryErrorMessage = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_NoQuery_Error);

	/// <summary>Returns true if the federated results Web Part is in SharePoint Designer; otherwise, false.</summary>
	protected bool _IsInDesigner;

	private SearchProvider _DefaultSearchProvider = SearchProvider.SharepointSearch;

	private bool _IsSearchProviderInitialized;

	private SPDateFormat _DateFormat = SPDateFormat.DateOnly;

	private string _XslHash;

	private bool _BeforeOnInit = true;

	private string _DefaultRankingModelID = string.Empty;

	private bool _IsLocationPeople;

	private string _WebpartID;

	private string XslHash
	{
		get
		{
			if (_BeforeOnInit)
			{
				throw new InvalidOperationException();
			}
			if (string.IsNullOrEmpty(_XslHash))
			{
				_XslHash = DfwpCacheRead(Storage.Shared, "SearchResultsBaseXslHashCacheKey", forceSharedAppCache: false) as string;
			}
			return _XslHash;
		}
		set
		{
			if (_BeforeOnInit)
			{
				throw new InvalidOperationException();
			}
			if (string.IsNullOrEmpty(value))
			{
				_XslHash = null;
			}
			else
			{
				_XslHash = value;
			}
			DfwpCacheWrite(Storage.Shared, "SearchResultsBaseXslHashCacheKey", forceSharedAppCache: false, _XslHash, base.CacheXslTimeOut);
		}
	}

	public override string Xsl
	{
		get
		{
			if (base.Xsl != null)
			{
				return base.Xsl;
			}
			return string.Empty;
		}
		set
		{
			if (HttpContext.Current == null)
			{
				base.Xsl = value;
				return;
			}
			string text = null;
			if (!string.IsNullOrEmpty(value) && !string.IsNullOrEmpty(value.Trim()))
			{
				text = GetHash(value.Trim());
			}
			if (_xsl != null && _xsl != value && (value == null || value.Trim() != _xsl.Trim()) && !string.Equals(text, XslHash, StringComparison.Ordinal))
			{
				ResetXslCache();
				ResetXslHashCache();
			}
			try
			{
				if (!_BeforeOnInit && string.IsNullOrEmpty(XslHash) && !string.IsNullOrEmpty(text))
				{
					XslHash = text;
				}
			}
			catch (InvalidOperationException)
			{
			}
			if (string.IsNullOrEmpty(value))
			{
				_xsl = null;
			}
			else
			{
				_xsl = value;
			}
		}
	}

	/// <summary>Gets or sets the number of rows to return for each search results page.</summary>
	/// <returns>The number of rows that are returned for each search results page.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public short ResultsPerPage
	{
		get
		{
			return _ResultsPerPage;
		}
		set
		{
			_ResultsPerPage = value;
		}
	}

	/// <summary>Gets or sets the maximum number of characters in the URL for a federated search result item. </summary>
	/// <returns>The number of characters.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public int CharactersInUrl
	{
		get
		{
			return _CharactersInUrl;
		}
		set
		{
			if (value < 0 || value > 2048)
			{
				throw new WebPartPageUserException(string.Format(_MaxCharactersExceededError, 2048, value));
			}
			_CharactersInUrl = value;
		}
	}

	/// <summary>Gets or sets the maximum number of characters allowed in the summary that is displayed for a federated search result item. </summary>
	/// <returns>The number of characters.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public int CharactersInSummary
	{
		get
		{
			return _CharactersInSummary;
		}
		set
		{
			if (value < 0 || value > 10000)
			{
				throw new WebPartPageUserException(string.Format(_MaxCharactersExceededError, 10000, value));
			}
			_CharactersInSummary = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether duplicate items should be removed from the federated search results.</summary>
	/// <returns>true to remove duplicate items from the search results; otherwise, false.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool RemoveDuplicates
	{
		get
		{
			return _RemoveDuplicates;
		}
		set
		{
			_RemoveDuplicates = value;
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether stemming is enabled.</summary>
	/// <returns>true if stemming is enabled; otherwise, false.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool EnableStemming
	{
		get
		{
			return _EnableStemming;
		}
		set
		{
			_EnableStemming = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool EnablePhonetic
	{
		get
		{
			return _EnablePhonetic;
		}
		set
		{
			_EnablePhonetic = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool EnableNicknames
	{
		get
		{
			return _EnableNicknames;
		}
		set
		{
			_EnableNicknames = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether noise words are included in the search query passed to the federated location.</summary>
	/// <returns>true if noise words are not included in the search query; otherwise, false if they are included in the search query.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool IgnoreNoise
	{
		get
		{
			return _IgnoreNoise;
		}
		set
		{
			_IgnoreNoise = value;
		}
	}

	/// <summary>Gets or sets a fixed query for the federated results Web Part.</summary>
	/// <returns>A string specifying the fixed query.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string FixedQuery
	{
		get
		{
			return _FixedQuery;
		}
		set
		{
			_FixedQuery = value;
		}
	}

	/// <summary>Gets or sets additional query terms passed with the search query to the federated location.</summary>
	/// <returns>A string containing additional terms for the search query.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string AppendedQuery
	{
		get
		{
			return _AppendedQuery;
		}
		set
		{
			_AppendedQuery = value;
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether the More Results link should be displayed in the federated results Web Part.</summary>
	/// <returns>true if the link should be displayed; otherwise, false.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool ShowMoreLink
	{
		get
		{
			return _ShowMoreLink;
		}
		set
		{
			_ShowMoreLink = value;
		}
	}

	/// <summary>Gets or sets the text displayed for the More Results link.</summary>
	/// <returns>A string specifying the link text.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string MoreLinkLabel
	{
		get
		{
			return _MoreLinkLabel;
		}
		set
		{
			_MoreLinkLabel = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string MoreLinkUrl
	{
		get
		{
			return _MoreLinkUrl;
		}
		set
		{
			_MoreLinkUrl = value;
		}
	}

	/// <summary>Gets or sets a Boolean value indicating whether the federated results Web Part uses the XSLT transformation specified in the federated location’s definition.</summary>
	/// <returns>true if the federated results Web Part uses the XSLT specified in the location definition; otherwise, false if the XSLT is specified in the Web Part’s Xsl property.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool UseLocationVisualization
	{
		get
		{
			return _UseLocationVisualisation;
		}
		set
		{
			_UseLocationVisualisation = value;
		}
	}

	/// <summary>Specifies the list of properties that are retrieved from the federated search location.</summary>
	/// <returns>A string containing the XML specifying the properties that are returned for the federated search location.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string PropertiesToRetrieve
	{
		get
		{
			return _PropertiesToRetrieve;
		}
		set
		{
			_PropertiesToRetrieve = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to display error messages.</summary>
	/// <returns>true to display error messages, otherwise false.
	/// </returns>
	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_ShowMessages", "", "SearchResults_ShowMessages_ToolTip")]
	[WebBrowsable(true)]
	public bool ShowMessages
	{
		get
		{
			return _ShowMessages;
		}
		set
		{
			_ShowMessages = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public SPDateFormat DateFormat
	{
		get
		{
			return _DateFormat;
		}
		set
		{
			_DateFormat = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string DefaultRankingModelID
	{
		get
		{
			return _DefaultRankingModelID;
		}
		set
		{
			_DefaultRankingModelID = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool IsLocationPeople
	{
		get
		{
			return _IsLocationPeople;
		}
		set
		{
			_IsLocationPeople = value;
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether the federated results Web Part should render.</summary>
	/// <returns>true if the Web Part should render; otherwise, false.</returns>
	protected bool ShouldRender
	{
		get
		{
			return _ShouldRender;
		}
		set
		{
			_ShouldRender = value;
		}
	}

	/// <summary>Gets a Boolean value that specifies whether the federated location configured for the federated results Web Part is ready to serve the search query.</summary>
	/// <returns>true if the federated location is ready to serve the query; otherwise, false.</returns>
	protected bool IsLocationTriggered
	{
		get
		{
			EnsureWebpartReady();
			SearchResultsBaseDatasource searchResultsBaseDatasource = DataSource as SearchResultsBaseDatasource;
			if (!searchResultsBaseDatasource.IsTriggered)
			{
				ShouldRender = false;
				return false;
			}
			return true;
		}
	}

	/// <summary>Gets the tool part for the federated results Web Part. </summary>
	protected abstract ToolPart ToolPart { get; }

	private Microsoft.Office.Server.Search.WebControls.QueryReader QueryReader
	{
		get
		{
			return _QReader;
		}
		set
		{
			_QReader = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to suppress JavaScript calls to wire the search results base links if the results are delayed on asynchronous Web Parts.</summary>
	/// <returns>true to suppress JavaScript calls; otherwise, false.
	/// </returns>
	protected bool IsWireSRBLinksSuppressed
	{
		get
		{
			return _IsWireSRBLinksSuppressed;
		}
		set
		{
			_IsWireSRBLinksSuppressed = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to suppress query logging initialization and script registration.</summary>
	/// <returns>true to suppress query logging initialization and script registration; otherwise, false.
	/// </returns>
	protected bool IsQueryLoggingInitSuppressed
	{
		get
		{
			return _IsQueryLoggingInitSuppressed;
		}
		set
		{
			_IsQueryLoggingInitSuppressed = value;
		}
	}

	/// <summary>Gets a Boolean value that specifies whether query logging is enabled for the federated results Web Part. </summary>
	/// <returns>true if query logging is enabled; otherwise, false.</returns>
	protected bool IsQueryLoggingEnabled
	{
		get
		{
			if (!_IsQueryLoggingInitialized)
			{
				_IsQueryLoggingEnabled = GetSearchServiceApplicationInfo()?.QueryLoggingEnabled ?? false;
				_IsQueryLoggingInitialized = true;
			}
			return _IsQueryLoggingEnabled;
		}
	}

	protected SearchProvider DefaultSearchProvider
	{
		get
		{
			if (!_IsSearchProviderInitialized)
			{
				SearchServiceApplicationInfo searchServiceApplicationInfo = GetSearchServiceApplicationInfo();
				if (searchServiceApplicationInfo != null)
				{
					_DefaultSearchProvider = searchServiceApplicationInfo.DefaultSearchProvider;
				}
				_IsSearchProviderInitialized = true;
			}
			return _DefaultSearchProvider;
		}
	}

	protected virtual string DefaultSearchLocation
	{
		get
		{
			if (DefaultSearchProvider == SearchProvider.FASTSearch)
			{
				return "FASTSearch";
			}
			return "LocalSearchIndex";
		}
	}

	/// <summary>Gets or sets the <see cref="T:Microsoft.Office.Server.Search.Query.QueryInfo" /> object for the federated results Web Part.</summary>
	protected QueryInfo QueryInfo
	{
		get
		{
			return _QueryInfo;
		}
		set
		{
			_QueryInfo = value;
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether the search query should be logged.</summary>
	/// <returns>true if the query should be logged; otherwise, false.</returns>
	protected bool ShouldLogQuery
	{
		get
		{
			return _ShouldLogQuery;
		}
		set
		{
			_ShouldLogQuery = value;
		}
	}

	internal string WebpartId
	{
		get
		{
			if (!string.IsNullOrEmpty(ID))
			{
				return ID;
			}
			if (string.IsNullOrEmpty(_WebpartID))
			{
				_WebpartID = Guid.NewGuid().ToString();
			}
			return _WebpartID;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.WebControls.SearchResultsBaseWebPart" /> class.</summary>
	public SearchResultsBaseWebPart()
	{
		AllowConnect = false;
		_QueryError = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.CreateQueryUIErrorObject() as Microsoft.Office.Server.Search.WebControls.QueryUIError;
		if (HttpContext.Current != null)
		{
			int lCID = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.SiteCulture.LCID;
			if (Array.IndexOf(Microsoft.Office.Server.Search.WebControls.SearchResultsConstants.EnableStemmingLanguages, lCID) >= 0)
			{
				_EnableStemming = true;
			}
		}
	}

	private static string GetHash(string valueToHash)
	{
		string result = null;
		if (string.IsNullOrEmpty(valueToHash))
		{
			return result;
		}
		string text = valueToHash.Trim();
		if (string.IsNullOrEmpty(text))
		{
			return result;
		}
		byte[] bytes = Encoding.Unicode.GetBytes(text);
		byte[] array = null;
		try
		{
			using MD5 mD = MD5.Create();
			if (mD != null && bytes != null)
			{
				array = mD.ComputeHash(bytes);
			}
		}
		catch (ObjectDisposedException ex)
		{
			ULS.SendTraceTag(1731685493u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Error while generating the hash. Ex: {0}", ex.ToString());
		}
		catch (CryptographicException ex2)
		{
			ULS.SendTraceTag(1731685494u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Error while generating the hash. Ex: {0}", ex2.ToString());
		}
		if (array != null && array.Length > 0)
		{
			result = Convert.ToBase64String(array);
		}
		return result;
	}

	private void ResetXslHashCache()
	{
		if (HttpContext.Current != null)
		{
			_XslHash = null;
			DfwpCacheWrite(Storage.Shared, "SearchResultsBaseXslHashCacheKey", forceSharedAppCache: false, string.Empty, base.CacheXslTimeOut);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IDesignerEventAccessor.OnDesignerLoad(EventArgs e)
	{
		_IsInDesigner = true;
		OnLoad(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IDesignerEventAccessor.OnDesignerPreRender(EventArgs e)
	{
		OnPreRender(e);
	}

	/// <summary>Changes the XSL argument list generated by the base class before it is passed to the XSL transform.</summary>
	/// <param name="argList">The argument list generated by the base class.</param>
	protected override void ModifyXsltArgumentList(ArgumentClassWrapper argList)
	{
		EnsureWebpartReady();
		argList.SetParameter("SummaryMaxLength", string.Empty, CharactersInSummary);
		argList.SetParameter("UrlMaxLength", string.Empty, CharactersInUrl);
		argList.SetParameter("ShowMoreLink", string.Empty, ShowMoreLink);
		argList.SetParameter("IdPrefix", string.Empty, "SRB_" + QueryInfo.NormalizeWebPartIdForScript(WebpartId) + "_");
		argList.SetParameter("ResultsPerPage", string.Empty, ResultsPerPage);
		argList.SetParameter("WebpartTitle", string.Empty, Title);
		argList.SetParameter("DefaultIconDescription", string.Empty, _DefaultIconAltText);
		argList.SetParameter("ResponsibilitiesLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRResponsibilities));
		argList.SetParameter("SkillsLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRSkills));
		argList.SetParameter("InterestsLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRInterests));
		argList.SetParameter("PastProjectsLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRPastProjects));
		argList.SetParameter("SchoolLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRSchool));
		argList.SetParameter("MembershipLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRMemberships));
		argList.SetParameter("AboutMeLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRAboutMe));
		argList.SetParameter("ParentOrgsLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRParentOrgs));
		argList.SetParameter("ViewHiearchyLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRViewReportingHiearchy));
		argList.SetParameter("ProfileViewLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_ProfileViewHeading));
		argList.SetParameter("UpdateProfileLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_UpdateProfile));
		argList.SetParameter("QueriesFoundYouLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_QueriesFoundYouHeading));
		argList.SetParameter("UpdateProfileKeywordLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_UpdateProfileKeyword));
		argList.SetParameter("SelfSearchLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_SelfSearchHeading));
		argList.SetParameter("NoKeywordLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_QueriesFoundYouNoKeyword));
		argList.SetParameter("AddToMyColleaguesText", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_AddAsColleague));
		argList.SetParameter("BaseOfficeLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRBaseOfficeLocation));
		argList.SetParameter("SummaryLabel", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRSummary));
		argList.SetParameter("MeHeaderValue", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRMe));
		argList.SetParameter("CollHeaderValue", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRColleague));
		argList.SetParameter("CollOfCollHeaderValue", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCRColleagueOfColleague));
		argList.SetParameter("EveryoneHeaderValue", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PCREveryone));
		argList.SetParameter("RecommendationText", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_RecommendedResult));
		SearchResultsBaseDatasource searchResultsBaseDatasource = DataSource as SearchResultsBaseDatasource;
		if (ShowMoreLink)
		{
			argList.SetParameter("MoreLinkLabel", string.Empty, MoreLinkLabel);
			if (searchResultsBaseDatasource != null)
			{
				string value = (string.IsNullOrEmpty(searchResultsBaseDatasource.GetView().MoreLink) ? string.Empty : searchResultsBaseDatasource.GetView().MoreLink);
				argList.SetParameter("MoreLink", string.Empty, value);
			}
		}
		argList.SetParameter("IsDesignMode", string.Empty, base.DesignMode ? "True" : "False");
		Microsoft.Office.Server.Search.WebControls.KeywordQueryReader keywordQueryReader = QueryReader as Microsoft.Office.Server.Search.WebControls.KeywordQueryReader;
		bool flag = true;
		if (keywordQueryReader != null)
		{
			flag = keywordQueryReader.IsFirstPage;
		}
		argList.SetParameter("IsFirstPage", string.Empty, flag);
		Microsoft.Office.Server.Search.WebControls.SearchResultsBaseRuntime value2 = new Microsoft.Office.Server.Search.WebControls.SearchResultsBaseRuntime();
		argList.AddExtensionObject("http://schemas.microsoft.com/WebParts/v3/searchresults/runtime", value2);
		if (searchResultsBaseDatasource != null && !string.IsNullOrEmpty(searchResultsBaseDatasource.RankingModelID))
		{
			argList.SetParameter("RankingModelID", string.Empty, searchResultsBaseDatasource.RankingModelID);
		}
		base.ModifyXsltArgumentList(argList);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		_BeforeOnInit = false;
	}

	/// <summary>Raises the Load event for the Web Part.</summary>
	/// <param name="e">An EventArgs object that contains the event data.</param>
	protected override void OnLoad(EventArgs e)
	{
		try
		{
			EnsureWebpartReady();
			base.OnLoad(e);
			try
			{
				if (SPContext.Current != null && SPContext.Current.Site != null)
				{
					Microsoft.Office.Server.Search.WebControls.SearchCommon.GetScopeNameByScopeID(SPContext.Current.Site.ID, 1);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1731343160u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Error while fetching AllSites scope. {0}", ex);
			}
		}
		catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex2)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, ShowMessages));
			if (ex2.InnerException != null)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex2.ToString());
			}
		}
		catch (Exception ex3)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex3, ShowMessages));
		}
	}

	/// <summary>Reserved for future use.</summary>
	protected override bool ConnectToDataSourceControl()
	{
		return false;
	}

	/// <summary>Raises the PreRender event for the Web Part.</summary>
	/// <param name="e">An EventArgs object that contains the event data.</param>
	protected override void OnPreRender(EventArgs e)
	{
		try
		{
			if (ShouldRender)
			{
				RegisterClickHandlers();
				if (!IsQueryLoggingInitSuppressed && IsQueryLoggingEnabled)
				{
					if (!IsWireSRBLinksSuppressed)
					{
						SetQueryInfoValues();
					}
					RegisterQueryLoggingScripts();
				}
			}
			base.OnPreRender(e);
		}
		catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, ShowMessages));
			if (ex.InnerException != null)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
			}
		}
		catch (Exception ex2)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, ShowMessages));
		}
	}

	/// <summary>Renders the HTML returned by the HtmlTextWriter. </summary>
	/// <param name="writer"></param>
	protected override void Render(HtmlTextWriter writer)
	{
		if (ShouldRender)
		{
			base.Render(writer);
		}
	}

	/// <summary>Renders the HTML for the federated results Web Part.</summary>
	/// <param name="output"></param>
	protected override void RenderWebPart(HtmlTextWriter output)
	{
		if (!ShowMessages)
		{
			base.RenderWebPart(output);
		}
		else if (_QueryError.HasError && _QueryError.IsFatal)
		{
			output.Write("<div class=\"srch-wperror\" id=\"SRW_Error_" + WebpartId + "\" >");
			output.Write(_QueryError.ToHtmlString());
			output.Write("</div>");
		}
		else
		{
			output.Write(_QueryError.ToHtmlString());
			base.RenderWebPart(output);
		}
	}

	/// <summary>Returns the localized name, category, and description of the specified resource.</summary>
	/// <returns>A string that contains the localized name, category, and description.
	/// </returns>
	/// <param name="strId">A string that contains the identifier for the resource.</param>
	public override string LoadResource(string strId)
	{
		string stringByStringId = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetStringByStringId(strId);
		if (stringByStringId != null)
		{
			return stringByStringId;
		}
		return base.LoadResource(strId);
	}

	/// <summary>Determines which tool parts are displayed in the tool pane of the federated results Web Part, and the order in which they are displayed.</summary>
	public override ToolPart[] GetToolParts()
	{
		ToolPart toolPart = ToolPart;
		if (toolPart == null)
		{
			return base.GetToolParts();
		}
		WebPartToolPart webPartToolPart = new WebPartToolPart();
		CustomPropertyToolPart customPropertyToolPart = new CustomPropertyToolPart();
		return new ToolPart[3] { toolPart, webPartToolPart, customPropertyToolPart };
	}

	protected override void CreateChildControls()
	{
		if (_QueryError.HasError)
		{
			return;
		}
		string name = Title + " AddAssemblyReference";
		using (new SPMonitoredScope(name))
		{
			string[] array = null;
			if (_assemblyReferences == null)
			{
				array = new string[1];
			}
			else
			{
				array = new string[_assemblyReferences.Length + 1];
				for (int i = 0; i < _assemblyReferences.Length; i++)
				{
					array[i] = _assemblyReferences[i];
				}
			}
			array[array.Length - 1] = "<%@ Register TagPrefix=\"SearchWC\" Namespace=\"Microsoft.Office.Server.Search.WebControls\" Assembly=\"Microsoft.Office.Server.Search, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c\" %>";
			_assemblyReferences = array;
		}
		base.CreateChildControls();
	}

	protected override bool RequiresWebPartClientScript()
	{
		return false;
	}

	/// <summary>Verifies that the federated results Web Part is ready to execute the search query.</summary>
	protected void EnsureWebpartReady()
	{
		try
		{
			if (!_Initialized && !_QueryError.HasError)
			{
				LoadQueryReader();
				CreateDataSource();
				ConfigureDataSourceProperties();
				if (!(DataSource is SearchResultsBaseDatasource searchResultsBaseDatasource))
				{
					ULS.SendTraceTag(1684943991u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Data source is null.");
					throw new WebPartPageUserException(_DataSourceIsNullError);
				}
				searchResultsBaseDatasource.AllPropertiesSet();
				SetQueryLoggingValues();
				SetVisualization();
				CreateQueryInfo();
				_Initialized = true;
			}
		}
		catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, ShowMessages));
			if (ex.InnerException != null)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
			}
		}
		catch (Exception ex2)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, ShowMessages));
		}
	}

	/// <summary>Creates the data source control for the federated results Web Part.</summary>
	protected abstract void CreateDataSource();

	/// <summary>Configures the federated results Web Part’s connection to the federated location.</summary>
	protected virtual void ConfigureDataSourceProperties()
	{
		if (!(DataSource is SearchResultsBaseDatasource searchResultsBaseDatasource))
		{
			ULS.SendTraceTag(1684943992u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Data source is null.");
			throw new WebPartPageUserException(_DataSourceIsNullError);
		}
		Microsoft.Office.Server.Search.WebControls.KeywordQueryReader keywordQueryReader = QueryReader as Microsoft.Office.Server.Search.WebControls.KeywordQueryReader;
		if (!string.IsNullOrEmpty(FixedQuery))
		{
			searchResultsBaseDatasource.Query = FixedQuery;
		}
		else if (keywordQueryReader != null)
		{
			searchResultsBaseDatasource.Query = keywordQueryReader.Keywords;
		}
		searchResultsBaseDatasource.SupplementalQuery = AppendedQuery;
		if (!base.DesignMode && string.IsNullOrEmpty(searchResultsBaseDatasource.Query) && string.IsNullOrEmpty(searchResultsBaseDatasource.SupplementalQuery))
		{
			ULS.SendTraceTag(1684943993u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchResultsBase: Either no query has been specified or Advanced search query is being executed. This webpart doesnt support advanced search query.");
			throw new Microsoft.Office.Server.Search.WebControls.SrhdcNoKeywordException(_NoQueryErrorMessage, 0);
		}
		searchResultsBaseDatasource.ResultsPerPage = ResultsPerPage;
		searchResultsBaseDatasource.RemoveDuplicates = RemoveDuplicates;
		searchResultsBaseDatasource.EnableStemming = EnableStemming;
		searchResultsBaseDatasource.EnablePhonetic = EnablePhonetic;
		searchResultsBaseDatasource.EnableNicknames = EnableNicknames;
		searchResultsBaseDatasource.DateFormat = DateFormat;
		searchResultsBaseDatasource.IgnoreNoise = IgnoreNoise;
		searchResultsBaseDatasource.UseLocationVisualization = UseLocationVisualization;
		if (!searchResultsBaseDatasource.UseLocationVisualization)
		{
			searchResultsBaseDatasource.PropertiesToRetrieve = PropertiesToRetrieve;
		}
		if (!base.DesignMode)
		{
			searchResultsBaseDatasource.QueryLanguage = null;
			if (keywordQueryReader != null && keywordQueryReader.QueryLanguageID != -1)
			{
				try
				{
					searchResultsBaseDatasource.QueryLanguage = new CultureInfo(keywordQueryReader.QueryLanguageID);
					ULS.SendTraceTag(1701590885u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "SearchResultsBase: Set query languge to '{0}' from query reader", searchResultsBaseDatasource.QueryLanguage.LCID);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1701590886u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "SearchResultsBase: LCID '{0}' from query reader is not valid: {1}", keywordQueryReader.QueryLanguageID, ex);
					searchResultsBaseDatasource.QueryLanguage = null;
				}
			}
			if (searchResultsBaseDatasource.QueryLanguage == null)
			{
				UserPreference userPreference = UserPreference.GetUserPreference();
				if (userPreference != null && userPreference.QueryLanguages != null && userPreference.QueryLanguages.Length > 0)
				{
					try
					{
						searchResultsBaseDatasource.QueryLanguage = new CultureInfo(userPreference.QueryLanguages[0]);
						ULS.SendTraceTag(1701590887u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "SearchResultsBase: Set query languge to '{0}' from default user preference language", searchResultsBaseDatasource.QueryLanguage.LCID);
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(1701590888u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "SearchResultsBase: LCID '{0}' from user preference is not valid: {1}", userPreference.QueryLanguages[0], ex2);
						searchResultsBaseDatasource.QueryLanguage = null;
					}
				}
			}
			CoreResultsWebPart coreResultsWebPart = this as CoreResultsWebPart;
			if (searchResultsBaseDatasource.QueryLanguage == null && coreResultsWebPart != null)
			{
				string querySideLanguage = coreResultsWebPart.QuerySideLanguage;
				int result = -1;
				int.TryParse(querySideLanguage, out result);
				if (result > 0)
				{
					try
					{
						searchResultsBaseDatasource.QueryLanguage = new CultureInfo(result);
					}
					catch (ArgumentException ex3)
					{
						ULS.SendTraceTag(1714976368u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "SearchResultsBase: UserLanguage '{0}' from user webpart is not valid: {1}", querySideLanguage, ex3);
					}
				}
			}
			if (searchResultsBaseDatasource.QueryLanguage == null)
			{
				if (Page.Request.UserLanguages != null && Page.Request.UserLanguages.Length > 0)
				{
					try
					{
						searchResultsBaseDatasource.QueryLanguage = new CultureInfo(Page.Request.UserLanguages[0]);
						ULS.SendTraceTag(1701590889u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "SearchResultsBase: Set query languge to '{0}' from user browser", searchResultsBaseDatasource.QueryLanguage.LCID);
					}
					catch (Exception ex4)
					{
						ULS.SendTraceTag(1684943994u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "SearchResultsBase: Ignoring exception in CultureInfo ctor and using the language of the thread instead.: {0}", ex4.ToString());
						searchResultsBaseDatasource.QueryLanguage = CultureInfo.CurrentCulture;
					}
				}
				else
				{
					searchResultsBaseDatasource.QueryLanguage = CultureInfo.CurrentCulture;
				}
			}
		}
		else
		{
			searchResultsBaseDatasource.QueryLanguage = CultureInfo.CurrentCulture;
		}
		if (!string.IsNullOrEmpty(DefaultRankingModelID))
		{
			searchResultsBaseDatasource.RankingModelID = DefaultRankingModelID;
		}
		searchResultsBaseDatasource.IsLocationPeople = IsLocationPeople;
	}

	/// <summary>Sets the XSLT transformation used to display the search results, properties retrieved, and sample data for the federated results Web Part.</summary>
	protected abstract void SetVisualization();

	private void LoadQueryReader()
	{
		QueryReader = Microsoft.Office.Server.Search.WebControls.KeywordQueryReader.GetInstance(Page);
	}

	internal string GetLocalSharePointTenantId()
	{
		if (!(DataSource is SearchResultsBaseDatasource searchResultsBaseDatasource))
		{
			return string.Empty;
		}
		SearchResultsBaseDatasourceView searchResultsBaseDatasourceView = searchResultsBaseDatasource.GetView();
		if (searchResultsBaseDatasourceView == null)
		{
			return string.Empty;
		}
		LocationList locationList = searchResultsBaseDatasourceView.LocationList;
		if (locationList == null)
		{
			return string.Empty;
		}
		using (List<Location>.Enumerator enumerator = locationList.GetEnumerator())
		{
			if (enumerator.MoveNext())
			{
				Location current = enumerator.Current;
				return GetLocalSharePointTenantId(current).ToString();
			}
		}
		return string.Empty;
	}

	internal Guid GetLocalSharePointTenantId(Location location)
	{
		if (location.LocationRuntime is SharePointSearchRuntime sharePointSearchRuntime)
		{
			return sharePointSearchRuntime.TenantId;
		}
		return Guid.Empty;
	}

	/// <summary>Creates the <see cref="T:Microsoft.Office.Server.Search.Query.QueryInfo" /> object if query logging is enabled.</summary>
	protected void CreateQueryInfo()
	{
		if (IsQueryLoggingEnabled)
		{
			_QueryInfo = new QueryInfo();
		}
	}

	/// <summary>Sets the values for the <see cref="T:Microsoft.Office.Server.Search.Query.QueryInfo" /> object if query logging is enabled. </summary>
	protected virtual void SetQueryInfoValues()
	{
		if (!(DataSource is SearchResultsBaseDatasource searchResultsBaseDatasource) || QueryInfo == null)
		{
			ShouldLogQuery = false;
			return;
		}
		SearchResultsBaseDatasourceView searchResultsBaseDatasourceView = searchResultsBaseDatasource.GetView();
		if (searchResultsBaseDatasourceView == null)
		{
			ShouldLogQuery = false;
			return;
		}
		QueryInfo.LogType = QueryLogType.Click;
		LocationList locationList = searchResultsBaseDatasourceView.LocationList;
		bool flag = false;
		if (locationList == null || locationList.Count == 0)
		{
			QueryInfo.QueryGuid = Guid.NewGuid().ToString();
			QueryInfo.UserName = Thread.CurrentPrincipal.Identity.Name;
			QueryInfo.QueryString = ((Microsoft.Office.Server.Search.WebControls.KeywordQueryReader)QueryReader).GetSearchedQueryString();
			QueryInfo.StartItem = ((((Microsoft.Office.Server.Search.WebControls.KeywordQueryReader)QueryReader).StartAt <= 0) ? 1 : ((Microsoft.Office.Server.Search.WebControls.KeywordQueryReader)QueryReader).StartAt);
		}
		else
		{
			QueryInfo.QueryGuid = locationList[0].QueryInfo.QueryGuid;
			QueryInfo.SiteGuid = locationList[0].QueryInfo.SiteGuid;
			QueryInfo.UserName = locationList[0].QueryInfo.UserName;
			QueryInfo.QueryString = locationList[0].QueryInfo.QueryString;
			QueryInfo.ResultsUrl = locationList[0].QueryInfo.ResultsUrl;
			QueryInfo.StartItem = locationList[0].QueryInfo.StartItem;
			flag = true;
		}
		HttpContext current = HttpContext.Current;
		if (current != null && !flag)
		{
			QueryInfo.SiteGuid = SPControl.GetContextSite(current).ID.ToString();
			QueryInfo.ResultsUrl = ((SPAlternateUrl.ContextUri != null) ? SPAlternateUrl.ContextUri.ToString() : string.Empty);
		}
		QueryInfo.SearchTime = DateTime.Now;
	}

	/// <summary>Registers the client scripts used for query logging.</summary>
	protected virtual void RegisterQueryLoggingScripts()
	{
		if (!ShouldLogQuery)
		{
			ULS.SendTraceTag(1684944177u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "ShouldLogQuery was set to false. So not registring the query logging scripts.");
			return;
		}
		string key = "SearchResultsBase_QLog_Scripts" + WebpartId;
		if (Page.ClientScript.IsStartupScriptRegistered(GetType(), key))
		{
			ULS.SendTraceTag(1684944178u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Query logging script is already registered.");
			return;
		}
		string startAt = "1";
		if (DataSource is SearchResultsBaseDatasource { StartAt: var startAt2 })
		{
			startAt = startAt2.ToString();
		}
		if (_QueryInfo != null && !string.IsNullOrEmpty(WebpartId))
		{
			Page.ClientScript.RegisterStartupScript(GetType(), key, _QueryInfo.GetQueryLoggingScript(Page, startAt, WebpartId, IsWireSRBLinksSuppressed, GetQueryLoggingRegularExpression()));
		}
	}

	protected virtual void RegisterClickHandlers()
	{
		string key = "SearchResultsBase_Click_Scripts";
		if (!Page.ClientScript.IsStartupScriptRegistered(Page.GetType(), key))
		{
			string script = "\r\n                    function getParentByNodeName(start, name)\r\n                    {\r\n\t                    if ((start != null) && (start != undefined)) \t\t\r\n\t                    {\r\n\t\t                    if ((start.nodeType == 1) && (start.nodeName == name))\r\n\t\t                    {\r\n\t\t\t                    return start;\r\n\t\t                    }\r\n\t\t                    else \r\n\t\t                    {\r\n\t\t\t                    return getParentByNodeName(start.parentNode, name);\r\n\t\t                    }\r\n\t                    }\r\n\t                    return null;\r\n                    }\r\n\r\n                    function SearchNavigate(evt)\r\n                    {\r\n\t                    if (evt == null) return;\r\n\t \r\n\t                    try\r\n\t                    {\r\n\t                        var element = getParentByNodeName(evt.target, 'A');\r\n\t                        if (element != null && element.id != null && (/^SRB_/.exec(element.id) || /^BBR_/.exec(element.id)))\r\n\t                        {\r\n\t\t                        var url = element.href;\t\t\r\n\t\t                        // same domain check\r\n\t\t                        if ((url != null) && (location.host != null) && (element.host != null) \r\n\t\t                            && (location.protocol == element.protocol) && (location.hostname.toLowerCase() == element.hostname.toLowerCase()))\r\n\t\t                        {                \r\n\t\t\t                        var dotPos = url.lastIndexOf('.');\r\n\t\t\t                        if (dotPos > -1)\r\n\t\t\t                        {\r\n\t\t\t\t                        if (url.substring(dotPos+1, dotPos+4).toLowerCase() == 'pdf')\r\n\t\t\t\t                        {\r\n\t\t\t\t\t                        if (window.ActiveXObject)\r\n\t\t\t\t\t                        {\r\n\t\t\t\t\t\t                        var pdfObj = new ActiveXObject('PdfFile.OpenDocuments');\r\n\t\t\t\t\t\t                        if (pdfObj != null)\r\n\t\t\t\t\t\t                        {\r\n\t\t\t\t\t\t\t                        if (pdfObj.ViewDocument2(window, url))\r\n\t\t\t\t\t\t\t                        {\t\t\t\t\t\t\t\t\t\t\r\n\t\t\t\t\t\t\t\t                        evt.returnValue = false;\t\t\t\t\t\t\t\t\t\r\n\t\t\t\t\t\t\t\t                        if (evt.preventDefault) evt.preventDefault();\t\r\n\t\t\t\t\t\t\t                        }\r\n\t\t\t\t\t\t                        }\r\n\t\t\t\t\t                        }\r\n\t\t\t\t                        }\t\t\r\n\t\t\t                        }\r\n\t\t                        }\r\n\t                        }\t\t\r\n                        }\r\n                        catch(e){}\r\n                    }\r\n\r\n                    $addHandler(window.document.documentElement, 'click', function(evt){SearchEnsureSOD();SearchNavigate(evt);}); ";
			Page.ClientScript.RegisterStartupScript(Page.GetType(), key, script, addScriptTags: true);
		}
	}

	internal virtual void SetQueryLoggingValues()
	{
		if (!(DataSource is SearchResultsBaseDatasource searchResultsBaseDatasource))
		{
			ULS.SendTraceTag(1702443056u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Data source is null.");
			throw new WebPartPageUserException(_DataSourceIsNullError);
		}
		SearchResultsBaseDatasourceView searchResultsBaseDatasourceView = searchResultsBaseDatasource.GetView();
		if (searchResultsBaseDatasourceView.LocationList == null)
		{
			return;
		}
		Microsoft.Office.Server.Search.WebControls.KeywordQueryReader keywordQueryReader = QueryReader as Microsoft.Office.Server.Search.WebControls.KeywordQueryReader;
		foreach (Location location in searchResultsBaseDatasourceView.LocationList)
		{
			if (location == null)
			{
				continue;
			}
			location.QueryInfo.Location = location.Config.InternalName;
			HttpContext current2 = HttpContext.Current;
			if (current2 != null)
			{
				location.QueryInfo.ReferrerUrl = ((current2.Request.UrlReferrer != null) ? current2.Request.UrlReferrer.GetLeftPart(UriPartial.Path) : string.Empty);
				location.QueryInfo.ResultsUrl = ((SPAlternateUrl.ContextUri != null) ? SPAlternateUrl.ContextUri.ToString() : string.Empty);
				location.QueryInfo.SiteGuid = ((SPControl.GetContextSite(current2) != null) ? SPControl.GetContextSite(current2).ID.ToString() : string.Empty);
			}
			if (location.Config.Type != LocationType.OpenSearch && keywordQueryReader != null)
			{
				location.QueryInfo.ContextualScope = keywordQueryReader.ContextualScope;
				location.QueryInfo.ContextualScopeUrl = keywordQueryReader.ContextualScopeUrl;
				string[] array = new string[1];
				if (string.IsNullOrEmpty(array[0] = keywordQueryReader.Scope) && keywordQueryReader.IsPeopleScope)
				{
					array[0] = Microsoft.Office.Server.Search.WebControls.SearchCommon.GetScopeNameByScopeID(0);
				}
				location.QueryInfo.Scopes = array;
				location.QueryInfo.ClientType = QueryLogClientType.UI;
			}
		}
	}

	internal static SearchServiceApplicationInfo GetSearchServiceApplicationInfo()
	{
		SPServiceContext current = SPServiceContext.Current;
		if (current == null)
		{
			return null;
		}
		SearchServiceApplicationProxy searchServiceApplicationProxy = (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(current);
		if (searchServiceApplicationProxy == null)
		{
			return null;
		}
		return searchServiceApplicationProxy.GetCachedSearchServiceApplicationInfo();
	}

	internal virtual string GetQueryLoggingRegularExpression()
	{
		string text = QueryInfo.NormalizeWebPartIdForScript(WebpartId);
		return "/^(SRB_" + text + "_)/";
	}

	internal void RecordFatalError(Exception ex)
	{
		_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, ex.Message);
	}

	internal void RecordFatalError(string message)
	{
		_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, message);
	}

	internal void RecordInfoMessage(string message)
	{
		_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, message);
	}

	internal void RecordDataXmlAsInfo(XPathNavigator navigator)
	{
		if (navigator != null && _QueryError.ShowMessageHistoryOnRender)
		{
			RecordInfoMessage(navigator.InnerXml);
		}
	}
}

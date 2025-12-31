using System;
using System.Collections.Specialized;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using System.Xml.Serialization;
using System.Xml.XPath;
using Microsoft.SharePoint.Search.Query;
using Microsoft.SharePoint.Search.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Search.Internal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ComVisible(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:CoreResultsWebPart")]
public class CoreResultsWebPart : DataFormWebPart
{
	private const string PagingCookieVSName = "PagingCookie";

	private const string IdPrefixParameterName = "IdPrefix";

	private const string IdPrefixString = "SRB_";

	internal SearchResultHiddenObject srho;

	protected XmlDocument xmlResponseDoc;

	internal IQueryUIError error;

	internal int errorId;

	protected bool bIsSrhdcError;

	protected bool bIsNoKeywordException;

	protected bool bForceOnInit = true;

	internal static char[] split = new char[1] { '?' };

	private static int[] enableStemmingLanguages = new int[66]
	{
		1045, 1055, 1038, 1029, 1035, 1032, 1026, 1039, 1062, 1063,
		1048, 2072, 2074, 3098, 1051, 1060, 1058, 1056, 1099, 1097,
		1098, 1100, 1049, 1031, 3079, 5127, 4103, 2055, 1036, 2060,
		11276, 3084, 9228, 12300, 15372, 5132, 13324, 6156, 14348, 58380,
		8204, 10252, 4108, 7180, 3082, 1034, 11274, 16394, 13322, 9226,
		5130, 7178, 12298, 17418, 4106, 18442, 58378, 2058, 19466, 6154,
		15370, 10250, 20490, 21514, 14346, 8202
	};

	private string strUniqueNamePrefix;

	private StringCollection selectColumnsCollection;

	private int _ScopeID = -1;

	private string _Scope;

	private short _ResultsPerPage = 10;

	private short _SentencesInSummary = 3;

	private short _HighestResultPage = 1000;

	private ResultsView _view;

	private string _DefaultRankingModelID = string.Empty;

	private bool _DuplicatesRemoved = true;

	private bool _StemmingEnabled;

	private bool _NoiseIgnored = true;

	private string mSelectColumnsXml = string.Empty;

	private bool _showMessages = true;

	private bool _ShowSearchResults = true;

	private bool _showActionLinks = true;

	private bool _RelevanceView = true;

	private bool _DateView = true;

	private QueryId _qryID;

	private string _FixedQuery;

	private string _MoreResults;

	private string _MoreResultsLink;

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public int ScopeID
	{
		get
		{
			return _ScopeID;
		}
		set
		{
			_ScopeID = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRScope", "", "SearchResults_CRScope_ToolTip")]
	[WebBrowsable(true)]
	public string Scope
	{
		get
		{
			return _Scope;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_Scope = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRPerPage", "SearchResults_CR", "SearchResults_CRPerPage_ToolTip")]
	[WebBrowsable(true)]
	public short ResultsPerPage
	{
		get
		{
			return _ResultsPerPage;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			if (value < 1 || value > 50)
			{
				throw new WebPartPageUserException(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRPerPage_Error));
			}
			_ResultsPerPage = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRSentInSummary", "SearchResults_CR", "SearchResults_CRSentInSummary_ToolTip")]
	[WebBrowsable(true)]
	public short SentencesInSummary
	{
		get
		{
			return _SentencesInSummary;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			if (value < 1 || value > 10)
			{
				throw new WebPartPageUserException(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRSentInSummary_Error));
			}
			_SentencesInSummary = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRHighestPage", "SearchResults_CR", "SearchResults_CRHighestPage_ToolTip")]
	[WebBrowsable(true)]
	public short HighestResultPage
	{
		get
		{
			return _HighestResultPage;
		}
		set
		{
			if (value < 1 || value > 10000)
			{
				throw new WebPartPageUserException(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRHighestPage_Error));
			}
			_HighestResultPage = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRResultsView", "SearchResults_CR", "SearchResults_CRResultsView_ToolTip")]
	[WebBrowsable(true)]
	public ResultsView View
	{
		get
		{
			return _view;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_view = value;
			bForceOnInit = true;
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
			WebPartPlatform.Current.DemandPermission();
			_DefaultRankingModelID = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRRemoveDuplicates", "SearchResults_CRQueryOptions", "SearchResults_CRRemoveDuplicates_ToolTip")]
	[WebBrowsable(true)]
	public bool DuplicatesRemoved
	{
		get
		{
			return _DuplicatesRemoved;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_DuplicatesRemoved = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CREnableStemming", "SearchResults_CRQueryOptions", "SearchResults_CREnableStemming_ToolTip")]
	[WebBrowsable(true)]
	public bool StemmingEnabled
	{
		get
		{
			return _StemmingEnabled;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_StemmingEnabled = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRPermitNoise", "SearchResults_CRQueryOptions", "SearchResults_CRPermitNoise_ToolTip")]
	[WebBrowsable(true)]
	public bool NoiseIgnored
	{
		get
		{
			return _NoiseIgnored;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_NoiseIgnored = value;
			bForceOnInit = true;
		}
	}

	[PersistenceMode(PersistenceMode.InnerProperty)]
	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRSelectColumns", "SearchResults_CRQueryOptions", "SearchResults_CRSelectColumns_ToolTip")]
	[WebBrowsable(true)]
	public string SelectColumns
	{
		get
		{
			return mSelectColumnsXml;
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				ValidateColumnsXml(value);
				mSelectColumnsXml = value;
			}
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_ShowMessages", "", "SearchResults_ShowMessages_ToolTip")]
	[WebBrowsable(true)]
	public bool ShowMessages
	{
		get
		{
			return _showMessages;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_showMessages = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRSearchResults", "", "SearchResults_CRSearchResults_ToolTip")]
	[WebBrowsable(true)]
	public bool ShowSearchResults
	{
		get
		{
			return _ShowSearchResults;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_ShowSearchResults = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRActionLinks", "", "SearchResults_CRActionLinks_ToolTip")]
	[WebBrowsable(true)]
	public bool ShowActionLinks
	{
		get
		{
			return _showActionLinks;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_showActionLinks = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRRelevanceView", "", "SearchResults_CRRelevanceViewToolTip")]
	[WebBrowsable(true)]
	public bool RelevanceView
	{
		get
		{
			return _RelevanceView;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_RelevanceView = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRDateView", "", "SearchResults_CRDateView_ToolTip")]
	[WebBrowsable(true)]
	public bool DateView
	{
		get
		{
			return _DateView;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_DateView = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_QueryId", "SearchResults_CRQueryOptions", "SearchResults_QueryId_ToolTip")]
	[WebBrowsable(true)]
	public QueryId QueryNumber
	{
		get
		{
			return _qryID;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_qryID = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRFixedQuery", "SearchResults_CRFixedQuery", "SearchResults_CRFixedQuery_ToolTip")]
	[WebBrowsable(true)]
	public string FixedQuery
	{
		get
		{
			return _FixedQuery;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			if (value != null && value.Length > 1000)
			{
				throw new WebPartPageUserException(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchBox_ErrorChars), value.Length, (ushort)1000));
			}
			if (value != null && value.Length > 0)
			{
				_FixedQuery = value;
			}
			else
			{
				_FixedQuery = null;
			}
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRMoreLabel", "SearchResults_CRFixedQuery", "SearchResults_CRMoreLabel_ToolTip")]
	[WebBrowsable(true)]
	public string MoreResultsText
	{
		get
		{
			return _MoreResults;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			if (value != null && value.Length >= 300)
			{
				throw new WebPartPageUserException(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchBox_ErrorChars), value.Length, (ushort)300));
			}
			_MoreResults = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRMoreLink", "SearchResults_CRFixedQuery", "SearchResults_CRMoreLink_ToolTip")]
	[WebBrowsable(true)]
	public string MoreResultsLink
	{
		get
		{
			return _MoreResultsLink;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_MoreResultsLink = value;
			bForceOnInit = true;
		}
	}

	protected override bool ShouldToolPartShowDataSourceID => false;

	protected override bool ShouldToolPartShowParameterBindings => false;

	[SharePointPermission(SecurityAction.Assert, ObjectModel = true)]
	public CoreResultsWebPart()
	{
		error = WebPartPlatform.Current.CreateQueryUIErrorObject();
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<root xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">\r\n    <Columns>");
		StringEnumerator enumerator = Configuration.Properties.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				stringBuilder.Append("\r\n        <Column Name=\"");
				stringBuilder.Append(current);
				stringBuilder.Append("\"/>");
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		stringBuilder.Append("\r\n    </Columns>\r\n    </root>\r\n    ");
		mSelectColumnsXml = stringBuilder.ToString();
		if (HttpContext.Current != null)
		{
			int lCID = WebPartPlatform.Current.SiteCulture.LCID;
			if (Array.IndexOf(enableStemmingLanguages, lCID) >= 0)
			{
				_StemmingEnabled = true;
			}
		}
	}

	public override string LoadResource(string strId)
	{
		string stringByStringId = WebPartPlatform.Current.GetStringByStringId(strId);
		if (stringByStringId != null)
		{
			return stringByStringId;
		}
		return base.LoadResource(strId);
	}

	public override ToolPart[] GetToolParts()
	{
		ToolPart[] toolParts = base.GetToolParts();
		if (ShowActionLinks && !ShowSearchResults)
		{
			if (toolParts == null)
			{
				return new ToolPart[1]
				{
					new CoreResultsToolPart()
				};
			}
			ToolPart[] array = toolParts;
			int num = array.Length;
			int num2 = 0;
			for (int i = 0; i < array.Length; i++)
			{
				if (array[i] is CustomPropertyToolPart)
				{
					array[i] = null;
					num2++;
				}
			}
			num = num - num2 + 1;
			ToolPart[] array2 = new ToolPart[num];
			array2[0] = new CoreResultsToolPart();
			int num3 = 1;
			for (int j = 0; j < array.Length; j++)
			{
				if (array[j] != null)
				{
					array2[num3] = array[j];
					num3++;
				}
			}
			return array2;
		}
		if (toolParts != null && toolParts.Length == 3)
		{
			ToolPart toolPart = toolParts[0];
			toolParts[0] = toolParts[2];
			toolParts[2] = toolParts[1];
			toolParts[1] = toolPart;
		}
		return toolParts;
	}

	protected virtual void SetPropertiesOnHiddenObject()
	{
		srho = SearchResultHiddenObject.GetSRHDC(this, QueryNumber);
		if (ShowActionLinks && !ShowSearchResults)
		{
			return;
		}
		srho.NeedCoreResults = true;
		srho.NoiseIgnored = _NoiseIgnored;
		srho.DuplicatesRemoved = _DuplicatesRemoved;
		srho.StemmingEnabled = _StemmingEnabled;
		srho.ResultView = View;
		srho.ResultsRequested = _ResultsPerPage;
		srho.SummaryLength = (short)(_SentencesInSummary * 90);
		srho.HighestResultsPage = _HighestResultPage;
		srho.EnableUrlSmashing = true;
		srho.SearchRequestProperties = selectColumnsCollection;
		srho.SiteUrl = new Uri(WebPartPlatform.Current.SiteUrl);
		if (_FixedQuery != null && _qryID != QueryId.Query1)
		{
			srho.KeywordQuery = _FixedQuery;
		}
		string text = Page.Request.QueryString[SearchCommon.m_csQIRankingModelIDArr[(int)_qryID]];
		if (string.IsNullOrEmpty(text) && _qryID == QueryId.Query1)
		{
			text = Page.Request.QueryString["rm"];
		}
		if (!string.IsNullOrEmpty(text))
		{
			srho.RankingModelID = text;
		}
		else if (!string.IsNullOrEmpty(DefaultRankingModelID))
		{
			srho.RankingModelID = DefaultRankingModelID;
		}
		srho.ApplicationName = WebPartPlatform.Current.ApplicationName;
		srho.SiteCulture = WebPartPlatform.Current.SiteCulture;
		srho.ImageIconUrl = "/" + WebPartPlatform.Current.SharedImagePathRelativeToSite;
		if (string.IsNullOrEmpty(srho.Scope))
		{
			if (string.IsNullOrEmpty(_Scope))
			{
				if (ScopeID < 0)
				{
				}
			}
			else
			{
				srho.Scope = _Scope;
			}
		}
		srho.FetchDataFromForm();
	}

	protected override void OnLoad(EventArgs e)
	{
	}

	protected override void OnInit(EventArgs e)
	{
		string xsl = Xsl;
		if (string.IsNullOrEmpty(xsl))
		{
			Xsl = $"<xsl:stylesheet version=\"1.0\" \r\n    xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" \r\n    xmlns:srwrt=\"http://schemas.microsoft.com/WebParts/v3/searchresults/runtime\"\r\n    xmlns:ddwrt=\"http://schemas.microsoft.com/WebParts/v2/DataView/runtime\">\r\n<xsl:output method=\"xml\" indent=\"no\"/>\r\n<xsl:param name=\"Keyword\" />\r\n<xsl:param name=\"ResultsBy\" />\r\n<xsl:param name=\"ViewByUrl\" />\r\n<xsl:param name=\"ShowDropDown\" />\r\n<xsl:param name=\"ViewByValue\" />\r\n<xsl:param name=\"SortBy\" />\r\n<xsl:param name=\"SortOptions\" />\r\n<xsl:param name=\"Relevancy\" />\r\n<xsl:param name=\"ModifiedDate\" />\r\n<xsl:param name=\"DropDownOption\" />\r\n<xsl:param name=\"Multiply\" />\r\n<xsl:param name=\"PictureTaken\" />\r\n<xsl:param name=\"IsNoKeyword\" />\r\n<xsl:param name=\"IsFixedQuery\" />\r\n<xsl:param name=\"ShowActionLinks\" />\r\n<xsl:param name=\"MoreResultsText\" />\r\n<xsl:param name=\"MoreResultsLink\" />\r\n<xsl:param name=\"CollapsingStatusLink\" />\r\n<xsl:param name=\"CollapseDuplicatesText\" />\r\n<xsl:param name=\"AlertMeLink\" />\r\n<xsl:param name=\"AlertMeText\" />\r\n<xsl:param name=\"SrchRSSText\" />\r\n<xsl:param name=\"SrchRSSLink\" />\r\n<xsl:param name=\"SearchProviderText\" />\r\n<xsl:param name=\"SearchProviderLink\" />\r\n<xsl:param name=\"SearchProviderAlt\"/>\r\n<xsl:param name=\"ShowMessage\" />\r\n<xsl:param name=\"IsThisListScope\" />\r\n<xsl:param name=\"DisplayDiscoveredDefinition\" select=\"True\" />\r\n<xsl:param name=\"NoFixedQuery\" />\r\n<xsl:param name=\"NoKeyword\" />\r\n<xsl:param name=\"ResultsNotFound\" />\r\n<xsl:param name=\"NoResultsSuggestion\" />\r\n<xsl:param name=\"NoResultsSuggestion1\" />\r\n<xsl:param name=\"NoResultsSuggestion2\" />\r\n<xsl:param name=\"NoResultsSuggestion3\" />\r\n<xsl:param name=\"NoResultsSuggestion4\" />\r\n<xsl:param name=\"NoResultsSuggestion5\" />\r\n<xsl:param name=\"AdditionalResources\" />\r\n<xsl:param name=\"AdditionalResources1\" />\r\n<xsl:param name=\"AdditionalResources2\" />\r\n<xsl:param name=\"IsSearchServer\" />\r\n<xsl:param name=\"Period\" />\r\n<xsl:param name=\"SearchHelp\" />\r\n<xsl:param name=\"Tags\" />\r\n<xsl:param name=\"Authors\" />\r\n<xsl:param name=\"Date\" />\r\n<xsl:param name=\"Size\" />\r\n<xsl:param name=\"ViewInBrowser\" />\r\n<xsl:param name=\"DefinitionIntro\" />\r\n<xsl:param name=\"IdPrefix\" />\r\n<xsl:param name=\"LangPickerHeading\" />\r\n<xsl:param name=\"LangPickerNodeSet\" />\r\n<xsl:param name=\"IsDesignMode\">True</xsl:param>\r\n\r\n<!-- When there is keywory to issue the search -->\r\n<xsl:template name=\"dvt_1.noKeyword\">\r\n  <span class=\"srch-description2\">\r\n  <xsl:choose>\r\n  <xsl:when test=\"$IsFixedQuery\">\r\n      <xsl:value-of select=\"$NoFixedQuery\" />\r\n  </xsl:when>\r\n   <xsl:otherwise>\r\n      <xsl:value-of select=\"$NoKeyword\" />\r\n   </xsl:otherwise>\r\n  </xsl:choose>\r\n  </span>       \r\n</xsl:template>\r\n\r\n\r\n<!-- When empty result set is returned from search -->\r\n<xsl:template name=\"dvt_1.empty\">\r\n <div class=\"srch-results\">\r\n  <xsl:if test=\"$AlertMeLink and $ShowActionLinks\">  \r\n    <span class=\"srch-alertme\" > <a href =\"{{$AlertMeLink}}\" id=\"CSR_AM1\" title=\"{{$AlertMeText}}\"><img style=\"vertical-align: middle;\" src=\"/_layouts/images/bell.gif\" alt=\"\" border=\"0\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$AlertMeText\" /></a>\r\n    </span>\r\n  </xsl:if>\r\n\r\n  <xsl:if test=\"string-length($SrchRSSLink) &gt; 0 and $ShowActionLinks\">     \r\n   <xsl:if test=\"$AlertMeLink\">  \r\n    |\r\n   </xsl:if>\r\n   <a type=\"application/rss+xml\" href =\"{{$SrchRSSLink}}\" title=\"{{$SrchRSSText}}\" id=\"SRCHRSSL\"><img style=\"vertical-align: middle;\" border=\"0\" src=\"/_layouts/images/rss.gif\" alt=\"\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$SrchRSSText\"/></a>\r\n   <xsl:if test=\"string-length($SearchProviderLink) &gt; 0\">  \r\n     |  \r\n     <a href =\"{{$SearchProviderLink}}\" title=\"{{$SearchProviderText}}\" ><img style=\"vertical-align: middle;\" border=\"0\" src=\"/_layouts/images/searchfolder.png\" alt=\"\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$SearchProviderText\"/></a>\r\n   </xsl:if> \r\n </xsl:if>\r\n </div>\r\n\r\n  <div class=\"srch-results\" accesskey=\"W\">\r\n  <span class=\"srch-description2\" id=\"CSR_NO_RESULTS\">\r\n   <p>\r\n       <xsl:value-of select=\"$ResultsNotFound\" />\r\n       <xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text>\r\n       <strong><xsl:value-of select=\"$Keyword\" /></strong>\r\n       <xsl:value-of select=\"$Period\" />\r\n   </p>\r\n   <h3>\r\n        <xsl:value-of select=\"$NoResultsSuggestion\" />\r\n   </h3>\r\n   <ul>\r\n        <li><xsl:value-of select=\"$NoResultsSuggestion1\" /></li>\r\n        <li><xsl:value-of select=\"$NoResultsSuggestion2\" /></li>\r\n        <li><xsl:value-of select=\"$NoResultsSuggestion3\" /></li>\r\n        <xsl:if test=\"string-length($NoResultsSuggestion4) &gt; 0\"> \r\n            <li><xsl:value-of select=\"$NoResultsSuggestion4\" /></li>\r\n        </xsl:if>\r\n        <xsl:if test=\"string-length($NoResultsSuggestion5) &gt; 0\">\r\n            <li><xsl:value-of select=\"$NoResultsSuggestion5\" /></li>\r\n        </xsl:if>\r\n    </ul>\r\n    <h3>\r\n        <xsl:value-of select=\"$AdditionalResources\" />\r\n   </h3>\r\n   <ul>\r\n        <li><xsl:value-of select=\"$AdditionalResources1\" /><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text>\r\n        <xsl:choose>\r\n          <xsl:when test=\"string-length($IsSearchServer) &gt; 0\">\r\n            <a href=\"javascript:HelpWindowKey('MSSEndUser_FindContent')\" label=\"$SearchHelp\"><xsl:value-of select=\"$SearchHelp\" /></a> \r\n          </xsl:when>\r\n          <xsl:otherwise>\r\n            <a href=\"javascript:HelpWindowKey('WSSEndUser_FindContent')\" label=\"$SearchHelp\"><xsl:value-of select=\"$SearchHelp\" /></a> \r\n          </xsl:otherwise>\r\n        </xsl:choose>\r\n        </li>\r\n        <li><xsl:value-of select=\"$AdditionalResources2\" /></li>\r\n    </ul>\r\n\r\n\r\n    \r\n  </span>\r\n  </div>\r\n</xsl:template>\r\n\r\n<!-- Main body template. Sets the Results view (Relevance or date) options -->\r\n<xsl:template name=\"dvt_1.body\">\r\n  <xsl:if test=\"$ShowActionLinks\">\r\n  <div class=\"srch-sort-right2\" accesskey=\"W\"> \r\n        <xsl:if test=\"$LangPickerNodeSet and count($LangPickerNodeSet) &gt; 0\">\r\n          <xsl:value-of select=\"$LangPickerHeading\"/>\r\n          <select class=\"srch-dropdown\" onchange=\"window.location.href=this.value\" id=\"langpickerdd\">\r\n            <xsl:for-each select=\"$LangPickerNodeSet\">\r\n              <xsl:element name=\"option\">\r\n                <xsl:attribute name=\"value\"><xsl:value-of select=\"@url\"/></xsl:attribute>\r\n                <xsl:if test=\"@selected = 'true'\">\r\n                  <xsl:attribute name=\"selected\">selected</xsl:attribute>\r\n                </xsl:if>\r\n                <xsl:value-of select=\"@title\"/>\r\n              </xsl:element>\r\n            </xsl:for-each>        \r\n          </select>\r\n          <xsl:text disable-output-escaping=\"yes\">&#8195;</xsl:text>\r\n        </xsl:if>\r\n<xsl:if test=\"$ShowDropDown = 'true'\">\r\n <xsl:value-of select=\"$SortBy\" /> \r\n<select id=\"dropdown\" title=\"{{$SortOptions}}\" onchange=\"PostToUrl(this.value)\" class=\"srch-dropdown\">\r\n  <xsl:if test=\"$DropDownOption = '0' or $ViewByUrl != ''\">\r\n    <xsl:element name=\"option\"> \r\n       <xsl:attribute name=\"value\"><xsl:value-of select=\"$ViewByUrl\"/></xsl:attribute>\r\n       <xsl:if test=\"$DropDownOption = '0'\"><xsl:attribute\r\nname=\"selected\">selected</xsl:attribute></xsl:if>\r\n       <xsl:value-of select=\"$Relevancy\"/>\r\n    </xsl:element>\r\n  </xsl:if>\r\n  <xsl:if test=\"$DropDownOption = '1' or $ViewByUrl != ''\">\r\n         <xsl:element name=\"option\"> \r\n       <xsl:attribute name=\"value\"><xsl:value-of select=\"$ViewByUrl\"/></xsl:attribute>\r\n       <xsl:if test=\"$DropDownOption = '1'\"><xsl:attribute\r\nname=\"selected\">selected</xsl:attribute></xsl:if>\r\n       <xsl:value-of select=\"$ModifiedDate\"/>\r\n   </xsl:element>\r\n  </xsl:if>  \r\n  </select>  \r\n</xsl:if>\r\n   <xsl:if test=\"$AlertMeLink\">  \r\n     <xsl:if test=\"$ShowDropDown = 'true'\">\r\n     </xsl:if>\r\n    <span class=\"srch-alertme\" > <a href =\"{{$AlertMeLink}}\" id=\"CSR_AM2\" title=\"{{$AlertMeText}}\"><img style=\"vertical-align: middle;\" src=\"/_layouts/images/bell.gif\" alt=\"\" border=\"0\"/></a><xsl:text disable-output-escaping=\"yes\">&#8195;</xsl:text>\r\n   </span>\r\n   </xsl:if>\r\n   <xsl:if test=\"string-length($SrchRSSLink) &gt; 0\">  \r\n     \r\n     <a type=\"application/rss+xml\" href =\"{{$SrchRSSLink}}\" title=\"{{$SrchRSSText}}\" id=\"SRCHRSSL\"><img style=\"vertical-align: middle;\" border=\"0\" src=\"/_layouts/images/rss.gif\" alt=\"\"/></a><xsl:text disable-output-escaping=\"yes\">&#8195;</xsl:text>\r\n   </xsl:if>\r\n   <xsl:if test=\"string-length($SearchProviderLink) &gt; 0\">    \r\n     <a href =\"{{$SearchProviderLink}}\" title=\"{{$SearchProviderAlt}}\" ><img style=\"vertical-align: middle;\" border=\"0\" src=\"/_layouts/images/searchfolder.png\" alt=\"\"/></a>\r\n   </xsl:if>\r\n  </div>\r\n  </xsl:if>\r\n  <div class=\"srch-results\" accesskey=\"W\">\r\n  <xsl:apply-templates />\r\n  </div>  \r\n  <xsl:call-template name=\"DisplayMoreResultsAnchor\" />\r\n</xsl:template><!-- This template is called for each result -->\r\n<xsl:template match=\"TotalResults\">\r\n</xsl:template>\r\n<xsl:template match=\"NumberOfResults\">\r\n</xsl:template>\r\n\r\n<xsl:template match=\"Result\"> \r\n  <xsl:variable name=\"id\" select=\"id\"/>\r\n  <xsl:variable name=\"currentId\" select=\"concat($IdPrefix,$id)\"/>\r\n  <xsl:variable name=\"url\" select=\"url\"/>\r\n  \r\n<xsl:choose>\r\n<xsl:when test=\"string-length(picturethumbnailurl) &gt; 0 and contentclass[. = 'STS_ListItem_PictureLibrary']\">\r\n  <div style=\" padding-top: 2px; padding-bottom: 2px;\">\r\n   <div class=\"srch-picture1\">\r\n      <img src=\"/_layouts/images/imageresult_16x16.png\" />\r\n   </div>\r\n   <div class=\"srch-picture2\">\r\n      <img class=\"srch-picture\" src=\"{{picturethumbnailurl}}\" alt=\"\" />\r\n   </div>\r\n      <span><ul class=\"srch-picturetext\">\r\n      <li class=\"srch-Title2 srch-Title5\">\r\n         <a href=\"{{$url}}\" id=\"{{concat('CSR_',$id)}}\" title=\"{{title}}\">\r\n         <xsl:choose>\r\n            <xsl:when test=\"hithighlightedproperties/HHTitle[. != '']\">\r\n              <xsl:call-template name=\"HitHighlighting\">\r\n                 <xsl:with-param name=\"hh\" select=\"hithighlightedproperties/HHTitle\" /> \r\n              </xsl:call-template>   \r\n            </xsl:when>\r\n            <xsl:otherwise><xsl:value-of select=\"title\"/></xsl:otherwise> \r\n         </xsl:choose>\r\n         </a>\r\n      </li>\r\n\r\n       <li>\r\n           <xsl:if test=\"string-length(picturewidth) &gt; 0 and string-length(pictureheight) &gt; 0\">\r\n              <xsl:value-of select=\"$Size\" />\r\n              <xsl:value-of select=\"picturewidth\" />\r\n\t\t      <xsl:value-of select=\"$Multiply\" />\r\n\t\t      <xsl:value-of select=\"pictureheight\" />\r\n            \r\n\t        <xsl:if test=\"string-length(size) &gt; 0\">       \r\n               <xsl:if test=\"number(size) &gt; 0\">\r\n                   <xsl:text disable-output-escaping=\"yes\">&#8195;</xsl:text>\r\n                  <xsl:choose>\r\n                      <xsl:when test=\"round(size div 1024) &lt; 1\"><xsl:value-of select=\"size\" /> Bytes</xsl:when>\r\n                      <xsl:when test=\"round(size div (1024 *1024)) &lt; 1\"><xsl:value-of select=\"round(size div 1024)\" />KB</xsl:when>\r\n                      <xsl:otherwise><xsl:value-of select=\"round(size div (1024 * 1024))\"/>MB</xsl:otherwise>\r\n                  </xsl:choose>    \r\n               </xsl:if>\r\n            </xsl:if>\r\n            </xsl:if>\r\n\r\n            <xsl:if test=\"string-length(datepicturetaken) &gt; 0\">\r\n                <xsl:text disable-output-escaping=\"yes\">&#8195;</xsl:text>\r\n                <xsl:value-of select=\"$PictureTaken\" />\r\n                <xsl:value-of select=\"datepicturetaken\" />\r\n             </xsl:if>\r\n\r\n             <xsl:if test=\"string-length(author) &gt; 0\">   \r\n                 <xsl:text disable-output-escaping=\"yes\">&#8195;</xsl:text>\r\n                 <xsl:value-of select=\"$Authors\" />\r\n                 <xsl:value-of select=\"author\" /> \r\n             </xsl:if>\r\n\r\n             <xsl:if test=\"string-length(write) &gt; 0\">   \r\n                 <xsl:text disable-output-escaping=\"yes\">&#8195;</xsl:text>\r\n                 <xsl:value-of select=\"$Date\" />\r\n                 <xsl:value-of select=\"write\" /> \r\n             </xsl:if> \r\n\r\n          </li>\r\n   \r\n          <li>  \r\n             <span class=\"srch-URL2\" id=\"{{concat($currentId,'_Url')}}\">     \r\n                  <xsl:choose>\r\n        <xsl:when test=\"hithighlightedproperties/HHUrl[. != '']\">\r\n           <xsl:call-template name=\"HitHighlighting\">\r\n              <xsl:with-param name=\"hh\" select=\"hithighlightedproperties/HHUrl\" /> \r\n           </xsl:call-template> \r\n        </xsl:when>\r\n       <xsl:otherwise>\r\n             <xsl:value-of select=\"url\"/>\r\n      </xsl:otherwise> \r\n      </xsl:choose>\r\n                \r\n             </span>           \t \r\n          </li></ul>\r\n       </span>\r\n     </div>\r\n     <div class=\"srch-clear\">\r\n       <img alt=\"\" src=\"/_layouts/images/blank.gif\" />\r\n     </div>    \r\n</xsl:when>\r\n<xsl:otherwise>\r\n  <div class=\"srch-Icon\" id=\"{{concat($currentId,'_Icon')}}\"> \r\n        <img align=\"absmiddle\" src=\"{{imageurl}}\" border=\"0\" alt=\"{{imageurl/@imageurldescription}}\" />\r\n  </div>\r\n  <div class=\"srch-Title2\">\r\n  <div class=\"srch-Title3\">\r\n    <!-- links with the file scheme only work in ie if they are unescaped. For  \r\n         this reason here we will render the link using disable-output-escaping if the url \r\n         begins with file.-->\r\n    <xsl:choose>\r\n      <xsl:when test=\"substring($url,1,5) = 'file:' and $IsDesignMode = 'False'\">\r\n        <xsl:text     disable-output-escaping=\"yes\">&lt;a href=\"</xsl:text>\r\n        <xsl:value-of disable-output-escaping=\"yes\" select=\"srwrt:HtmlAttributeEncode($url)\" />\r\n        <xsl:text     disable-output-escaping=\"yes\">\" id=\"</xsl:text>\r\n        <xsl:value-of disable-output-escaping=\"yes\" select=\"srwrt:HtmlAttributeEncode(concat($currentId,'_Title'))\" />\r\n        <xsl:text     disable-output-escaping=\"yes\">\" title=\"</xsl:text>\r\n        <xsl:value-of disable-output-escaping=\"yes\" select=\"srwrt:HtmlAttributeEncode(title)\" />\r\n        <xsl:text     disable-output-escaping=\"yes\">\"&gt;</xsl:text>\r\n        <xsl:choose>\r\n         <xsl:when test=\"hithighlightedproperties/HHTitle[. != '']\">\r\n          <xsl:call-template name=\"HitHighlighting\">\r\n           <xsl:with-param name=\"hh\" select=\"hithighlightedproperties/HHTitle\" /> \r\n          </xsl:call-template>   \r\n         </xsl:when>\r\n         <xsl:otherwise><xsl:value-of select=\"srwrt:HtmlEncode(title)\"/></xsl:otherwise> \r\n        </xsl:choose>\r\n        <xsl:text disable-output-escaping=\"yes\">&lt;/a&gt;</xsl:text>\r\n      </xsl:when>\r\n      <xsl:otherwise>\r\n        <a id=\"{{concat($currentId,'_Title')}}\">\r\n          <xsl:attribute name=\"href\">\r\n            <xsl:value-of  select=\"$url\"/>\r\n          </xsl:attribute>\r\n          <xsl:attribute name=\"title\">\r\n            <xsl:value-of select=\"title\"/>\r\n          </xsl:attribute>\r\n        <xsl:choose>\r\n         <xsl:when test=\"hithighlightedproperties/HHTitle[. != '']\">\r\n          <xsl:call-template name=\"HitHighlighting\">\r\n           <xsl:with-param name=\"hh\" select=\"hithighlightedproperties/HHTitle\" /> \r\n          </xsl:call-template>   \r\n         </xsl:when>\r\n         <xsl:otherwise><xsl:value-of select=\"title\"/></xsl:otherwise> \r\n        </xsl:choose>\r\n        </a>\r\n      </xsl:otherwise>\r\n    </xsl:choose>\r\n  </div>\r\n  </div>\r\n\r\n   <div class=\"srch-Description2\">\r\n   \r\n    <xsl:choose>\r\n    <xsl:when test=\"hithighlightedsummary[. != '']\">\r\n         <xsl:call-template name=\"HitHighlighting\">\r\n           <xsl:with-param name=\"hh\" select=\"hithighlightedsummary\" /> \r\n         </xsl:call-template> \r\n    </xsl:when>   \r\n     <xsl:when test=\"description[. != '']\">\r\n        <xsl:value-of select=\"description\"/>     \r\n     </xsl:when> \r\n     <xsl:otherwise>\r\n      <img alt=\"\" src=\"/_layouts/images/blank.gif\" height=\"0\" width=\"0\"/>\r\n     </xsl:otherwise>     \r\n    </xsl:choose>\r\n   </div >\r\n    \r\n\r\n    <div class=\"srch-Metadata2\">\r\n      <xsl:call-template name=\"DisplayAuthors\">\r\n      <xsl:with-param name=\"author\" select=\"author\" />\r\n     </xsl:call-template>   \r\n     <xsl:call-template name=\"DisplayDate\">\r\n      <xsl:with-param name=\"write\" select=\"write\" />\r\n     </xsl:call-template>        \r\n      <xsl:if test=\"string-length(popularsocialtag0) &gt; 0\">\r\n        <xsl:text disable-output-escaping=\"yes\">&#8195;</xsl:text>\r\n        <xsl:value-of select=\"$Tags\" />\r\n        <xsl:value-of select=\"popularsocialtag0\"/>         \r\n      <xsl:if test=\"string-length(popularsocialtag1) &gt; 0\">\r\n        ::\r\n        <xsl:value-of select=\"popularsocialtag1\"/>      \r\n      </xsl:if> \r\n      <xsl:if test=\"string-length(popularsocialtag2) &gt; 0\">\r\n        ::\r\n       <xsl:value-of select=\"popularsocialtag2\"/>      \r\n      </xsl:if> \r\n     </xsl:if>\r\n     <xsl:call-template name=\"DisplaySize\">\r\n      <xsl:with-param name=\"size\" select=\"size\" />\r\n     </xsl:call-template>  \r\n     <img style=\"display:none;\" alt=\"\" src=\"/_layouts/images/blank.gif\"/>\r\n    </div>\r\n\r\n    <p class=\"srch-Metadata1\">\r\n    <span><span class=\"srch-URL2\" id=\"{{concat($currentId,'_Url')}}\">     \r\n\r\n      <xsl:choose>\r\n        <xsl:when test=\"hithighlightedproperties/HHUrl[. != '']\">\r\n           <xsl:call-template name=\"HitHighlighting\">\r\n              <xsl:with-param name=\"hh\" select=\"hithighlightedproperties/HHUrl\" /> \r\n           </xsl:call-template> \r\n        </xsl:when>\r\n       <xsl:otherwise>\r\n           <xsl:value-of select=\"url\"/>\r\n       </xsl:otherwise> \r\n      </xsl:choose>\r\n      </span>\r\n     <xsl:call-template name=\"DisplayCollapsingStatusLink\">\r\n        <xsl:with-param name=\"status\" select=\"collapsingstatus\"/>\r\n        <xsl:with-param name=\"workid\" select=\"workid\"/>\r\n        <xsl:with-param name=\"id\" select=\"concat($currentId,'_CS')\"/>\r\n     </xsl:call-template>        \r\n      <xsl:call-template name=\"ViewInBrowser\">\r\n      <xsl:with-param name=\"browserlink\" select=\"serverredirectedurl\" />\r\n      <xsl:with-param name=\"currentId\" select=\"$currentId\" />\r\n    </xsl:call-template>           \r\n    </span>                \r\n    </p>\r\n   </xsl:otherwise>\r\n  </xsl:choose>\r\n</xsl:template>\r\n\r\n<xsl:template name=\"HitHighlighting\"> \r\n <xsl:param name=\"hh\" /> \r\n <xsl:apply-templates select=\"$hh\"/> \r\n</xsl:template>\r\n\r\n<xsl:template match=\"ddd\"> \r\n  &#8230;  \r\n</xsl:template> \r\n<xsl:template match=\"c0\"> \r\n    <strong><xsl:value-of select=\".\"/></strong>\r\n</xsl:template> \r\n<xsl:template match=\"c1\"> \r\n    <strong><xsl:value-of select=\".\"/></strong>\r\n</xsl:template> \r\n<xsl:template match=\"c2\"> \r\n    <strong><xsl:value-of select=\".\"/></strong>\r\n</xsl:template> \r\n<xsl:template match=\"c3\"> \r\n    <strong><xsl:value-of select=\".\"/></strong>\r\n</xsl:template> \r\n<xsl:template match=\"c4\"> \r\n    <strong><xsl:value-of select=\".\"/></strong>\r\n</xsl:template> \r\n<xsl:template match=\"c5\"> \r\n    <strong><xsl:value-of select=\".\"/></strong>\r\n</xsl:template> \r\n<xsl:template match=\"c6\"> \r\n    <strong><xsl:value-of select=\".\"/></strong>\r\n</xsl:template> \r\n<xsl:template match=\"c7\"> \r\n    <strong><xsl:value-of select=\".\"/></strong>\r\n</xsl:template> \r\n<xsl:template match=\"c8\"> \r\n    <strong><xsl:value-of select=\".\"/></strong>\r\n</xsl:template> \r\n<xsl:template match=\"c9\"> \r\n    <strong><xsl:value-of select=\".\"/></strong>\r\n</xsl:template> \r\n\r\n<xsl:template name=\"DisplayAuthors\">\r\n  <xsl:param name=\"author\" /> \r\n  <xsl:if test=\"string-length($author) &gt; 0\"> \r\n   <xsl:value-of select=\"$Authors\" />\r\n   <xsl:choose>\r\n   <xsl:when test=\"string-length(author_multival) &gt; 0\"> \r\n   <xsl:for-each select=\"author_multival\">\r\n    <xsl:variable name=\"p\" select=\"position()\"/>\r\n    <xsl:if test=\"$p &gt; 1\">\r\n       <xsl:text disable-output-escaping=\"yes\">&#44;</xsl:text> \r\n       <xsl:text disable-output-escaping=\"yes\">&#32;</xsl:text> \r\n    </xsl:if>\r\n    <xsl:value-of select=\".\"/>\r\n  </xsl:for-each>\r\n  </xsl:when>\r\n  <xsl:otherwise>\r\n   <xsl:value-of select=\"author\"/>      \r\n  </xsl:otherwise>\r\n  </xsl:choose>\r\n  </xsl:if>\r\n</xsl:template>\r\n\r\n<xsl:template name=\"DisplayDate\">\r\n  <xsl:param name=\"write\" /> \r\n  <xsl:if test=\"string-length($write) &gt; 0\"> \r\n   <xsl:if test=\"string-length(author) &gt; 0\">\r\n   <xsl:text disable-output-escaping=\"yes\">&#8195;</xsl:text> \r\n   </xsl:if>    \r\n   <xsl:value-of select=\"$Date\" />\r\n   <xsl:value-of select=\"write\"/>      \r\n  </xsl:if>\r\n</xsl:template>\r\n\r\n\r\n<!-- The size attribute for each result is prepared here -->\r\n<xsl:template name=\"DisplaySize\">\r\n  <xsl:param name=\"size\" /> \r\n  <xsl:if test=\"string-length($size) &gt; 0\">        \r\n   <xsl:if test=\"number($size) &gt; 0\">\r\n    <xsl:if test=\"string-length(write) &gt; 0 or string-length(author) &gt; 0\">    \r\n    <xsl:text disable-output-escaping=\"yes\">&#8195;</xsl:text>\r\n    </xsl:if>\r\n    <xsl:value-of select=\"$Size\" />\r\n    <xsl:choose>\r\n     <xsl:when test=\"round($size div 1024) &lt; 1\"><xsl:value-of select=\"$size\" /> Bytes</xsl:when>\r\n     <xsl:when test=\"round($size div (1024 *1024)) &lt; 1\"><xsl:value-of select=\"round($size div 1024)\" />KB</xsl:when>\r\n     <xsl:otherwise><xsl:value-of select=\"round($size div (1024 * 1024))\"/>MB</xsl:otherwise>\r\n    </xsl:choose>    \r\n   </xsl:if>\r\n  </xsl:if>\r\n</xsl:template>\r\n\r\n<xsl:template name=\"ViewInBrowser\">\r\n  <xsl:param name=\"browserlink\" />\r\n  <xsl:param name=\"currentId\" />\r\n  <xsl:if test=\"string-length($browserlink) &gt; 0\">\r\n    <span class=\"srch-urllink\"><a href=\"{{$browserlink}}\" id=\"{{concat($currentId,'_VBlink')}}\">\r\n      <xsl:value-of select=\"$ViewInBrowser\" />\r\n    </a></span>\r\n  </xsl:if>\r\n</xsl:template>\r\n\r\n<!-- A generic template to display string with non 0 string length (used for author and lastmodified time -->\r\n<xsl:template name=\"DisplayString\">\r\n  <xsl:param name=\"str\" />\r\n  <xsl:if test='string-length($str) &gt; 0'>   \r\n   - \r\n   <xsl:value-of select=\"$str\" /> \r\n  </xsl:if>\r\n</xsl:template>\r\n\r\n<!-- document collapsing link setup -->\r\n<xsl:template name=\"DisplayCollapsingStatusLink\">\r\n    <xsl:param name=\"status\"/>\r\n    <xsl:param name=\"workid\"/>\r\n    <xsl:param name=\"id\"/>\r\n    <xsl:if test=\"$CollapsingStatusLink\">\r\n      <xsl:choose>\r\n          <xsl:when test=\"$status=1\">\r\n              <xsl:variable name=\"CollapsingStatusHref\" select=\"concat(substring-before($CollapsingStatusLink, '$$COLLAPSE_PARAM$$'), 'duplicates:&quot;', $workid, '&quot;', substring-after($CollapsingStatusLink, '$$COLLAPSE_PARAM$$'))\"/>\r\n              <span class=\"srch-urllink\"><a href=\"{{$CollapsingStatusHref}}\" id=\"$id\" title=\"{{$CollapseDuplicatesText}}\">\r\n              <xsl:value-of select=\"$CollapseDuplicatesText\"/>\r\n              </a></span>\r\n          </xsl:when>\r\n      </xsl:choose>\r\n    </xsl:if>\r\n</xsl:template><!-- The \"view more results\" for fixed query -->\r\n<xsl:template name=\"DisplayMoreResultsAnchor\">\r\n  <xsl:if test=\"$MoreResultsLink\">\r\n   <a href=\"{{$MoreResultsLink}}\" id=\"{{concat($IdPrefix,'_MRL')}}\">\r\n    <xsl:value-of select=\"$MoreResultsText\"/> \r\n    </a>\r\n   </xsl:if>\r\n</xsl:template>\r\n\r\n<xsl:template match=\"All_Results/DiscoveredDefinitions\">\r\n  <xsl:variable name=\"FoundIn\" select=\"DDFoundIn\" />\r\n  <xsl:variable name=\"DDSearchTerm\" select=\"DDSearchTerm\" />\r\n  <xsl:if test=\"$DisplayDiscoveredDefinition = 'True' and string-length($DDSearchTerm) &gt; 0\">\r\n    <script language=\"javascript\">\r\n      function ToggleDefinitionSelection()\r\n      {{\r\n        var selection = document.getElementById(\"definitionSelection\");\r\n        if (selection.style.display == \"none\")\r\n        {{\r\n          selection.style.display = \"inline\";\r\n        }}\r\n        else\r\n        {{\r\n          selection.style.display = \"none\";\r\n        }}\r\n      }}\r\n    </script> \r\n    <div class=\"srch-Description2 srch-definition2\">\r\n      <a href=\"javascript:ToggleDefinitionSelection();\" id=\"{{concat($IdPrefix,'1_DEF')}}\" mss_definition=\"true\">\r\n        <xsl:value-of select=\"$DefinitionIntro\" /><strong><xsl:value-of select=\"$DDSearchTerm\"/></strong></a>\r\n      <div id=\"definitionSelection\" class=\"srch-Description2\" style=\"display:none;\">\r\n        <xsl:for-each select=\"DDefinitions/DDefinition\">\r\n          <br/>\r\n          <xsl:variable name=\"DDUrl\" select=\"DDUrl\" />\r\n          <img style=\"display:inline\" alt=\"\" src=\"/_layouts/images/discovered_definitions_bullet.png\" />\r\n          <xsl:value-of select=\"DDStart\"/>\r\n          <strong>\r\n            <xsl:value-of select=\"DDBold\"/>\r\n          </strong>\r\n          <xsl:value-of select=\"DDEnd\"/>\r\n          <br/>\r\n          <span class=\"srch-definition\">\r\n          <xsl:value-of select=\"$FoundIn\"/>\r\n          <xsl:text disable-output-escaping=\"yes\">&#160;</xsl:text>\r\n          <a href=\"{{$DDUrl}}\">\r\n          <xsl:value-of select=\"DDTitle\"/> \r\n          </a>\r\n          </span>\r\n        </xsl:for-each>\r\n      </div>\r\n    </div>\r\n  </xsl:if>   \r\n</xsl:template>\r\n\r\n<!-- XSL transformation starts here -->\r\n<xsl:template match=\"/\">\r\n  <xsl:if test=\"$AlertMeLink\">  \r\n   <input type=\"hidden\" name=\"P_Query\" />\r\n   <input type=\"hidden\" name=\"P_LastNotificationTime\" />\r\n  </xsl:if>\r\n  <xsl:choose>\r\n   <xsl:when test=\"$IsNoKeyword = 'True'\" >\r\n    <xsl:call-template name=\"dvt_1.noKeyword\" />\r\n   </xsl:when>\r\n   <xsl:when test=\"$ShowMessage = 'True'\">\r\n     <xsl:call-template name=\"dvt_1.empty\" />\r\n   </xsl:when>\r\n   <xsl:otherwise>\r\n    <xsl:call-template name=\"dvt_1.body\"/>      \r\n   </xsl:otherwise>\r\n  </xsl:choose>\r\n</xsl:template> \r\n\r\n<!-- End of Stylesheet -->\r\n</xsl:stylesheet>";
		}
		if (string.IsNullOrEmpty(base.SampleData))
		{
			base.SampleData = $"\r\n<All_Results>\r\n  <Result>\r\n    <workid>1</workid>\r\n    <rank>222</rank>\r\n    <title>{WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_SampleData_Title)}</title>\r\n    <author>{WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_SampleData_Author)}</author>\r\n    <size>1025</size>\r\n    <sitename>http://www.sample.com</sitename>\r\n    <url>http://www.sample.com/folder/document.aspx</url>\r\n    <imageurl>/_layouts/images/aspx16.gif</imageurl>\r\n    <description>{WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_SampleData_Description)}</description>\r\n    <write>{WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_SampleData_LastModified)}</write>\r\n  </Result>\r\n</All_Results>\r\n";
		}
		try
		{
			srho = SearchResultHiddenObject.GetSRHDC(this, QueryNumber);
			SetPropertiesOnHiddenObject();
			if (Page.Cache["SEARCHCACHE_KEY_ITEMIconsList"] == null)
			{
				SearchCommon.LoadIconNamesInCache(Page.Cache);
			}
			bForceOnInit = false;
			strUniqueNamePrefix = "S" + SearchWPCommon.HashString(UniqueID) + "_";
			base.OnInit(e);
		}
		catch (SrhdcException ex)
		{
			error.AddMessage(ErrorLevel.Fatal, ex.Message);
			bIsSrhdcError = true;
			errorId = ex.ErrorCode;
			if (ex.InnerException != null)
			{
				error.AddMessage(ErrorLevel.Info, ex.ToString());
			}
		}
		catch (Exception ex2)
		{
			error.AddMessage(ErrorLevel.Fatal, ex2.ToString());
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		EnsureChildControls();
		if (!bIsSrhdcError)
		{
			if (!Page.ClientScript.IsStartupScriptRegistered("__SRCH__CORERESULTS_SCRIPTS__"))
			{
				string script = "\r\n<script type=\"text/javascript\">\r\n/*<![CDATA[*/\r\nfunction PostToUrl(url){\r\n if(url == null || url.length <=0)\r\n  return;\r\n var F=document.forms[0];\r\n F.action = url;\r\n F.method = 'post';\r\n F.onsubmit=function(){};\r\n F.submit();\r\n}\r\n/*]]>*/\r\n</script>\r\n";
				Page.ClientScript.RegisterStartupScript(GetType(), "__SRCH__CORERESULTS_SCRIPTS__", script);
			}
			if (bForceOnInit)
			{
				srho.ForceRerun();
				SetPropertiesOnHiddenObject();
				ForceTransformRerun();
				bForceOnInit = false;
			}
			CssRegistration.Register("search.css");
			base.OnPreRender(e);
		}
	}

	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		if (bIsSrhdcError && !_showMessages)
		{
			return;
		}
		if (error.IsFatal)
		{
			writer.Write("<div id=\"CSR_" + errorId + "\" >");
			writer.Write(error.ToHtmlString());
			writer.Write("</div>");
			return;
		}
		if (bForceOnInit)
		{
			writer.Write("<span class=ms-descriptiontext>" + WebPartPlatform.Current.HtmlEncode("Refresh the page to see the latest changes.") + "</span>");
			return;
		}
		writer.Write(error.ToHtmlString());
		if (!ShowSearchResults && ShowActionLinks)
		{
			writer.Write("<div id=\"SAL\" class=\"srch-WPBody\" >");
		}
		else
		{
			writer.Write("<div id=\"CSR\" class=\"srch-WPBody\" >");
		}
		base.RenderWebPart(writer);
		writer.Write("</div>");
	}

	protected override void CreateChildControls()
	{
		try
		{
			base.CreateChildControls();
		}
		catch (Exception ex)
		{
			error.AddMessage(ErrorLevel.Fatal, ex.ToString());
		}
	}

	protected override bool ConnectToDataSourceControl()
	{
		return false;
	}

	protected override XPathNavigator GetXPathNavigator(string viewPath)
	{
		try
		{
			if (!ShowSearchResults)
			{
				xmlResponseDoc = new XmlDocument();
				XmlElement newChild = xmlResponseDoc.CreateElement("All_Results");
				xmlResponseDoc.AppendChild(newChild);
				return xmlResponseDoc.CreateNavigator();
			}
			xmlResponseDoc = srho.CoreResults;
			if (xmlResponseDoc != null)
			{
				error.AddMessage(ErrorLevel.Info, xmlResponseDoc.InnerXml);
				return xmlResponseDoc.CreateNavigator();
			}
			return null;
		}
		catch (SrhdcNoKeywordException)
		{
			xmlResponseDoc = new XmlDocument();
			XmlElement newChild2 = xmlResponseDoc.CreateElement("All_Results");
			xmlResponseDoc.AppendChild(newChild2);
			bIsNoKeywordException = true;
			return xmlResponseDoc.CreateNavigator();
		}
		catch (SrhdcException ex2)
		{
			error.AddMessage(ErrorLevel.Fatal, ex2.Message);
			bIsSrhdcError = true;
			errorId = ex2.ErrorCode;
			if (ex2.InnerException != null)
			{
				error.AddMessage(ErrorLevel.Info, ex2.ToString());
			}
			return null;
		}
		catch (Exception ex3)
		{
			error.AddMessage(ErrorLevel.Fatal, ex3.ToString());
			return null;
		}
	}

	protected override void ModifyXsltArgumentList(ArgumentClassWrapper argList)
	{
		string rawUrl = Page.Request.RawUrl;
		argList.SetParameter("ShowActionLinks", string.Empty, _showActionLinks);
		try
		{
			_ = srho.ResultsReturned;
		}
		catch (SrhdcNoKeywordException)
		{
			bIsNoKeywordException = true;
		}
		if (bIsNoKeywordException)
		{
			argList.SetParameter("IsNoKeyword", string.Empty, bIsNoKeywordException);
			if (_qryID != QueryId.Query1)
			{
				argList.SetParameter("IsFixedQuery", string.Empty, true);
			}
			return;
		}
		if (srho.ResultsReturned > 0)
		{
			argList.SetParameter("ShowMessage", string.Empty, false);
		}
		else
		{
			argList.SetParameter("ShowMessage", string.Empty, true);
		}
		IUrlBuilder urlBuilder = WebPartPlatform.Current.CreateUrlBuilder(rawUrl.Split(split)[0]);
		if (_DateView || _RelevanceView)
		{
			urlBuilder.CopyAllParams();
			urlBuilder.RemoveParam(SearchWPCommon.m_csQIViewArr[(int)_qryID]);
			urlBuilder.RemoveParam(SearchWPCommon.m_csQIStartAtArr[(int)_qryID]);
			if (_qryID == QueryId.Query1)
			{
				urlBuilder.RemoveParam("v");
				urlBuilder.RemoveParam("start");
			}
		}
		if (srho.ResultView == ResultsView.Relevance)
		{
			argList.SetParameter("ResultsBy", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRResultsBy) + WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRRelevance));
			if (_DateView)
			{
				urlBuilder.SetParam(SearchWPCommon.m_csQIViewArr[(int)_qryID], "date");
				string value = "javascript:PostToUrl('" + SPHttpUtility.EcmaScriptStringLiteralEncode(urlBuilder.URL) + "');";
				argList.SetParameter("ViewByUrl", string.Empty, value);
				argList.SetParameter("ViewByValue", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRViewBy) + WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRDate));
			}
		}
		else if (srho.ResultView == ResultsView.Modified_Date)
		{
			argList.SetParameter("ResultsBy", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRResultsBy) + WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRDate));
			if (_RelevanceView)
			{
				urlBuilder.SetParam(SearchWPCommon.m_csQIViewArr[(int)_qryID], "relevance");
				string value2 = "javascript:PostToUrl('" + SPHttpUtility.EcmaScriptStringLiteralEncode(urlBuilder.URL) + "');";
				argList.SetParameter("ViewByUrl", string.Empty, value2);
				argList.SetParameter("ViewByValue", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRViewBy) + WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRRelevance));
			}
		}
		if (_MoreResultsLink != null && _qryID != QueryId.Query1 && !string.IsNullOrEmpty(_FixedQuery))
		{
			if (string.IsNullOrEmpty(_MoreResults))
			{
				_MoreResults = "More results ...";
			}
			argList.SetParameter("MoreResultsText", string.Empty, _MoreResults);
			argList.SetParameter("MoreResultsLink", string.Empty, _MoreResultsLink);
		}
		if (_DuplicatesRemoved)
		{
			argList.SetParameter("CollapseDuplicatesText", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRViewDuplicates));
			IUrlBuilder urlBuilder2 = WebPartPlatform.Current.CreateUrlBuilder(rawUrl.Split(split)[0]);
			urlBuilder2.CopyAllParams();
			urlBuilder2.RemoveParam(SearchWPCommon.m_csQIStartAtArr[(int)_qryID]);
			if (_qryID == QueryId.Query1)
			{
				urlBuilder2.RemoveParam("start");
			}
			urlBuilder2.RemoveParam("k");
			string param = urlBuilder2.GetParam("k");
			if (!string.IsNullOrEmpty(param))
			{
				urlBuilder2.SetParam("k", param);
				string value3 = urlBuilder2.URL + "%20$$COLLAPSE_PARAM$$%20";
				argList.SetParameter("CollapsingStatusLink", string.Empty, value3);
			}
		}
		string value4 = srho.KeywordQuery;
		if (string.IsNullOrEmpty(value4))
		{
			value4 = string.Empty;
		}
		argList.SetParameter("Keyword", string.Empty, value4);
		argList.SetParameter("NoFixedQuery", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRNoFixedQuery));
		argList.SetParameter("NoKeyword", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRNoKeyword));
		argList.SetParameter("NoResults", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRNoResults));
		argList.SetParameter("NoResults1", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRNoResults1));
		argList.SetParameter("NoResults2", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRNoResults2));
		argList.SetParameter("NoResults3", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRNoResults3));
		argList.SetParameter("NoResults4", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRNoResults4));
		argList.SetParameter("DefinitionIntro", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_CRDefinition_Intro));
		argList.SetParameter("IdPrefix", string.Empty, "SRB_");
		argList.SetParameter("ResultsNotFound", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_ResultsNotFound));
		argList.SetParameter("NoResultsSuggestion", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_NoResultsSuggestion));
		argList.SetParameter("NoResultsSuggestion1", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_NoResultsSuggestion1));
		argList.SetParameter("NoResultsSuggestion2", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_NoResultsSuggestion2));
		argList.SetParameter("NoResultsSuggestion3", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_NoResultsSuggestion3));
		argList.SetParameter("AdditionalResources", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_AdditionalResources));
		argList.SetParameter("AdditionalResources1", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_AdditionalResources1));
		argList.SetParameter("AdditionalResources2", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_AdditionalResources2));
		argList.SetParameter("Period", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_Period));
		argList.SetParameter("SearchHelp", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_SearchHelp));
		argList.SetParameter("Authors", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_Authors));
		argList.SetParameter("Date", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_Date));
		argList.SetParameter("Size", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_Size));
		argList.SetParameter("ViewInBrowser", string.Empty, WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_ViewInBrowser));
	}

	private string PrefixPartSpecificID(string str)
	{
		return strUniqueNamePrefix + str;
	}

	private void ValidateColumnsXml(string columnsXml)
	{
		if (!string.IsNullOrEmpty(columnsXml))
		{
			XmlDocument xmlDocument = new XmlDocument();
			XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
			xmlReaderSettings.CloseInput = true;
			xmlReaderSettings.XmlResolver = null;
			XmlReaderSettings settings = xmlReaderSettings;
			using (XmlReader reader = XmlReader.Create(new StringReader(columnsXml), settings))
			{
				xmlDocument.Load(reader);
			}
			ParseColumnInfo(xmlDocument);
		}
	}

	private void ParseColumnInfo(XmlDocument doc)
	{
		if (selectColumnsCollection == null)
		{
			selectColumnsCollection = new StringCollection();
		}
		else
		{
			selectColumnsCollection.Clear();
		}
		XmlNodeList elementsByTagName = doc.GetElementsByTagName("Column");
		foreach (XmlElement item in elementsByTagName)
		{
			string attribute = item.GetAttribute("Name");
			selectColumnsCollection.Add(attribute);
		}
	}
}

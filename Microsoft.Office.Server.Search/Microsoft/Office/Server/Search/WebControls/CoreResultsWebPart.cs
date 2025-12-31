using System;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using System.Xml.Serialization;
using System.Xml.XPath;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Specifies the user interface (UI) control that displays the results for a search query in the Enterprise Search UI.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ComVisible(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:CoreResultsWebPart")]
public class CoreResultsWebPart : SearchResultsBaseWebPart
{
	private const string _PreviewWindowDefaultSize = "160";

	private const string ActionLinksWebpart = "ActionLinks";

	private const string LanguageNodeName = "language";

	private const short _CharactersPerSentence = 90;

	private string WebpartTypeName = string.Empty;

	internal QueryManager qdra;

	internal Microsoft.Office.Server.Search.WebControls.KeywordQueryReader queryReader;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected XmlDocument xmlResponseDoc;

	internal int errorId;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected bool bIsSrhdcError;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected bool bIsNoKeywordException;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected bool bForceOnInit = true;

	internal static char[] split = new char[1] { '?' };

	private string strCreateAlertMeFunc;

	private ResultSorting resultSorting;

	private string strUniqueNamePrefix;

	private StringCollection selectColumnsCollection;

	private Exception internalException;

	private int _ScopeID = -1;

	private string _Scope;

	private string _Location;

	private short _HighestResultPage = 1000;

	private string _sortXml = Microsoft.Office.Server.Search.WebControls.FS14SortProvider.DefaultFASTSearchSortXML;

	private ResultsView _DefaultSort;

	private SpellcheckMode _SpellcheckingMode = SpellcheckMode.Suggest;

	private string _QuerySideLanguage = "";

	private bool _EnableSimilarFind;

	private bool _EnableDocuementPreviewPowerPoint = true;

	private bool _EnableDocuementPreviewWord = true;

	private string _PreviewWindowSize = "160";

	private string _TotalNumberDocumentPreview = "10";

	private string _ConcurrentNumberDocumentPreview = "10";

	private ResubmitFlag _ResubmitFlag = ResubmitFlag.NoResubmit;

	private bool _displayDiscoveredDefinition = true;

	private bool _ShowLangPicker = true;

	private bool _ShowSearchResults = true;

	private bool _showActionLinks = true;

	private bool _ShowWindowsSearch = true;

	private bool _RelevanceView;

	private bool _DateView;

	private bool _DisplayAlertMeLink = true;

	private bool _DisplayRSSLink = true;

	private QueryId _qryID;

	private int _sharedPropertiesVersion = 3;

	/// <summary>Gets or sets the scope identifier (ID) for the Web Part.</summary>
	/// <returns>The scope ID.</returns>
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

	/// <summary>Gets or sets the name of the scope for the search results displayed in the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> Web Part.</summary>
	/// <returns>The string containing the scope name.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string Scope
	{
		get
		{
			return _Scope;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_Scope = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string Location
	{
		get
		{
			return _Location;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				_Location = string.Empty;
			}
			else
			{
				_Location = value;
			}
		}
	}

	/// <summary>Gets or sets the number of sentences to include in the summary for each result displayed in the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> Web Part.</summary>
	/// <returns>The number of sentences in the result summary.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public short SentencesInSummary
	{
		get
		{
			return (short)(base.CharactersInSummary / 90 + ((base.CharactersInSummary % 90 != 0) ? 1 : 0));
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (value < 1 || value > 112)
			{
				ULS.SendTraceTag(1731291704u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRSentInSummary_Error));
				return;
			}
			if (SentencesInSummary != value)
			{
				base.CharactersInSummary = value * 90;
			}
			bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets the maximum number of result pages to return for the query specified in the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> Web Part.</summary>
	/// <returns>The number of result pages to return.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRHighestPage", "", "SearchResults_CRHighestPage_ToolTip")]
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
				throw new WebPartPageUserException(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRHighestPage_Error));
			}
			_HighestResultPage = value;
			bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets the default sort view for the search results displayed in the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> Web Part. </summary>
	/// <returns>One of the enumeration values that specifies the view.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public ResultsView View
	{
		get
		{
			return DefaultSort;
		}
		set
		{
			DefaultSort = value;
		}
	}

	public string SortXml
	{
		get
		{
			return _sortXml;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_sortXml = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public ResultsView DefaultSort
	{
		get
		{
			return _DefaultSort;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_DefaultSort = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public SpellcheckMode SpellcheckingMode
	{
		get
		{
			return _SpellcheckingMode;
		}
		set
		{
			_SpellcheckingMode = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string QuerySideLanguage
	{
		get
		{
			return _QuerySideLanguage;
		}
		set
		{
			_QuerySideLanguage = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool EnableSimilarFind
	{
		get
		{
			return _EnableSimilarFind;
		}
		set
		{
			_EnableSimilarFind = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool EnableDocumentPreviewPowerPoint
	{
		get
		{
			return _EnableDocuementPreviewPowerPoint;
		}
		set
		{
			_EnableDocuementPreviewPowerPoint = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool EnableDocumentPreviewWord
	{
		get
		{
			return _EnableDocuementPreviewWord;
		}
		set
		{
			_EnableDocuementPreviewWord = value;
		}
	}

	public string PreviewWindowDefaultSize => "160";

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string PreviewWindowSize
	{
		get
		{
			return _PreviewWindowSize;
		}
		set
		{
			_PreviewWindowSize = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string TotalNumberDocumentPreview
	{
		get
		{
			return _TotalNumberDocumentPreview;
		}
		set
		{
			_TotalNumberDocumentPreview = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string ConcurrentNumberDocumentPreview
	{
		get
		{
			return _ConcurrentNumberDocumentPreview;
		}
		set
		{
			_ConcurrentNumberDocumentPreview = value;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public ResubmitFlag ResubmitFlag
	{
		get
		{
			return _ResubmitFlag;
		}
		set
		{
			_ResubmitFlag = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether discovered definitions are displayed in the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> Web Part.</summary>
	/// <returns>true if discovered definitions are displayed; otherwise, false.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_CRDiscDef", "", "SearchResults_CRDiscDef_ToolTip")]
	[WebBrowsable(true)]
	public bool DisplayDiscoveredDefinition
	{
		get
		{
			return _displayDiscoveredDefinition;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_displayDiscoveredDefinition = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool ShowLangPicker
	{
		get
		{
			return _ShowLangPicker;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_ShowLangPicker = value;
			bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets the properties to return for the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> Web Part's search query.</summary>
	/// <returns>The string containing the XML that specifies the managed property names.</returns>
	[PersistenceMode(PersistenceMode.InnerProperty)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string SelectColumns
	{
		get
		{
			return base.PropertiesToRetrieve;
		}
		set
		{
			if (!string.IsNullOrEmpty(value) && string.IsNullOrEmpty(base.PropertiesToRetrieve) && !base.UseLocationVisualization)
			{
				base.PropertiesToRetrieve = value;
			}
		}
	}

	/// <summary>Gets or sets a value that indicates whether search results are displayed in the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> Web Part.</summary>
	/// <returns>true if search results are displayed; otherwise, false.</returns>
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
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_ShowSearchResults = value;
			bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets a value that indicates whether the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> displays the Action links.</summary>
	/// <returns>true if the action links are displayed; otherwise, false.</returns>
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
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_showActionLinks = value;
			bForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool ShowWindowsSearch
	{
		get
		{
			return _ShowWindowsSearch;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_ShowWindowsSearch = value;
			bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> Web Part displays the link to sort results by the date modified.</summary>
	/// <returns>true if the link is displayed ; otherwise, false.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool RelevanceView
	{
		get
		{
			return _RelevanceView;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_RelevanceView = value;
			bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets a value that indicates whether the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> displays the link to sort results by the date modified.</summary>
	/// <returns>true if the link is displayed; otherwise, false.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool DateView
	{
		get
		{
			return _DateView;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_DateView = value;
			bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets a value that indicates whether the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> displays the Alert Me link.</summary>
	/// <returns>true if the link is displayed; otherwise, false.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool DisplayAlertMeLink
	{
		get
		{
			return _DisplayAlertMeLink;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_DisplayAlertMeLink = value;
			bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets a value that indicates whether the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> displays the RSS link.</summary>
	/// <returns>true if the link is displayed; otherwise, false.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool DisplayRSSLink
	{
		get
		{
			return _DisplayRSSLink;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_DisplayRSSLink = value;
			bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets the query identifier (ID) for the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> Web Part's query.</summary>
	/// <returns>One of the enumeration values that identify the query.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public QueryId QueryNumber
	{
		get
		{
			return _qryID;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_qryID = value;
			bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets the label text for the More Results link displayed in the <see cref="T:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> Web Part.</summary>
	/// <returns>The number of content items that match the scope rule.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string MoreResultsText
	{
		get
		{
			return base.MoreLinkLabel;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (value != null && value.Length >= 300)
			{
				throw new WebPartPageUserException(string.Format(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_ErrorChars), value.Length, (ushort)300));
			}
			base.MoreLinkLabel = value;
			bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets the URL for the More Results link displayed in the <see cref="T:Microsoft.Office.Server.Search.WebControls.AdvancedSearchBox" /> Web Part.</summary>
	/// <returns>The string that contains the URL.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string MoreResultsLink
	{
		get
		{
			return base.MoreLinkUrl;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			base.MoreLinkUrl = value;
			bForceOnInit = true;
		}
	}

	[DefaultValue(3)]
	[WebBrowsable(false)]
	[WebPartStorage(Storage.Shared)]
	public int SharedPropertiesVersion
	{
		get
		{
			return _sharedPropertiesVersion;
		}
		set
		{
			_sharedPropertiesVersion = value;
		}
	}

	internal virtual string V3_S2_CRWP_XSL => "\r\n<xsl:stylesheet version=\"1.0\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" >\r\n<xsl:param name=\"ResultsBy\" />\r\n<xsl:param name=\"ViewByUrl\" />\r\n<xsl:param name=\"ViewByValue\" />\r\n<xsl:param name=\"IsNoKeyword\" />\r\n<xsl:param name=\"IsFixedQuery\" />\r\n<xsl:param name=\"ShowActionLinks\" />\r\n<xsl:param name=\"MoreResultsText\" />\r\n<xsl:param name=\"MoreResultsLink\" />\r\n<xsl:param name=\"CollapsingStatusLink\" />\r\n<xsl:param name=\"CollapseDuplicatesText\" />\r\n<xsl:param name=\"AlertMeLink\" />\r\n<xsl:param name=\"AlertMeText\" />\r\n<xsl:param name=\"SrchRSSText\" />\r\n<xsl:param name=\"SrchRSSLink\" />\r\n<xsl:param name=\"ShowMessage\" />\r\n<xsl:param name=\"IsThisListScope\" />\r\n<xsl:param name=\"DisplayDiscoveredDefinition\" select=\"True\" />\r\n<xsl:param name=\"NoFixedQuery\" />\r\n<xsl:param name=\"NoKeyword\" />\r\n<xsl:param name=\"NoResults\" />\r\n<xsl:param name=\"NoResults1\" />\r\n<xsl:param name=\"NoResults2\" />\r\n<xsl:param name=\"NoResults3\" />\r\n<xsl:param name=\"NoResults4\" />\r\n<xsl:param name=\"DefinitionIntro\" />\r\n\r\n<!-- When there is keywory to issue the search -->\r\n<xsl:template name=\"dvt_1.noKeyword\">\r\n  <span class=\"srch-description\">\r\n  <xsl:choose>\r\n  <xsl:when test=\"$IsFixedQuery\">\r\n      <xsl:value-of select=\"$NoFixedQuery\" />\r\n  </xsl:when>\r\n   <xsl:otherwise>\r\n      <xsl:value-of select=\"$NoKeyword\" />\r\n   </xsl:otherwise>\r\n  </xsl:choose>\r\n  </span>       \r\n</xsl:template>\r\n\r\n\r\n<!-- When empty result set is returned from search -->\r\n<xsl:template name=\"dvt_1.empty\">\r\n <div class=\"srch-sort\">\r\n  <xsl:if test=\"$AlertMeLink and $ShowActionLinks\">  \r\n    <span class=\"srch-alertme\" > <a href =\"{$AlertMeLink}\" id=\"CSR_AM1\" title=\"{$AlertMeText}\"><img style=\"vertical-align: middle;\" src=\"/_layouts/images/bell.gif\" alt=\"\" border=\"0\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$AlertMeText\" /></a>\r\n    </span>\r\n  </xsl:if>\r\n\r\n  <xsl:if test=\"string-length($SrchRSSLink) &gt; 0 and $ShowActionLinks\">     \r\n   <xsl:if test=\"$AlertMeLink\">  \r\n    |\r\n   </xsl:if>\r\n   <a type=\"application/rss+xml\" href =\"{$SrchRSSLink}\" title=\"{$SrchRSSText}\" id=\"SRCHRSSL\"><img style=\"vertical-align: middle;\" border=\"0\" src=\"/_layouts/images/rss.gif\" alt=\"\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$SrchRSSText\"/></a>\r\n  </xsl:if>\r\n </div>\r\n <br/> <br/>\r\n\r\n  <span class=\"srch-description\" id=\"CSR_NO_RESULTS\">\r\n   <xsl:value-of select=\"$NoResults\" />\r\n\r\n    <ol>\r\n    <li><xsl:value-of select=\"$NoResults1\" /></li>\r\n    <li><xsl:value-of select=\"$NoResults2\" /></li>\r\n    <li><xsl:value-of select=\"$NoResults3\" /></li>\r\n    <li><xsl:value-of select=\"$NoResults4\" /></li>\r\n    </ol>\r\n  </span>\r\n</xsl:template>\r\n\r\n\r\n<!-- Main body template. Sets the Results view (Relevance or date) options -->\r\n<xsl:template name=\"dvt_1.body\">\r\n  <div class=\"srch-results\">\r\n  <xsl:if test=\"$ShowActionLinks\">\r\n  <div class=\"srch-sort\"> <xsl:value-of select=\"$ResultsBy\" /> \r\n   <xsl:if test=\"$ViewByUrl\">  \r\n     | \r\n    <a href =\"{$ViewByUrl}\" id=\"CSR_RV\" title=\"{$ViewByValue}\">              \r\n     <xsl:value-of select=\"$ViewByValue\" />\r\n    </a>  \r\n   </xsl:if>\r\n   <xsl:if test=\"$AlertMeLink\">  \r\n     | \r\n    <span class=\"srch-alertme\" > <a href =\"{$AlertMeLink}\" id=\"CSR_AM2\" title=\"{$AlertMeText}\"><img style=\"vertical-align: middle;\" src=\"/_layouts/images/bell.gif\" alt=\"\" border=\"0\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$AlertMeText\" /></a>\r\n    </span>\r\n   </xsl:if>\r\n   <xsl:if test=\"string-length($SrchRSSLink) &gt; 0\">  \r\n     | \r\n     <a type=\"application/rss+xml\" href =\"{$SrchRSSLink}\" title=\"{$SrchRSSText}\" id=\"SRCHRSSL\"><img style=\"vertical-align: middle;\" border=\"0\" src=\"/_layouts/images/rss.gif\" alt=\"\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$SrchRSSText\"/></a>\r\n   </xsl:if>\r\n  </div>\r\n  <br /><br />\r\n  </xsl:if>\r\n  <xsl:apply-templates />\r\n\r\n  </div>  \r\n  <xsl:call-template name=\"DisplayMoreResultsAnchor\" />\r\n</xsl:template><!-- This template is called for each result -->\r\n<xsl:template match=\"Result\"> \r\n  <xsl:variable name=\"id\" select=\"id\"/>\r\n  <xsl:variable name=\"url\" select=\"url\"/>\r\n  <span class=\"srch-Icon\"> \r\n   <a href=\"{$url}\" id=\"{concat('CSR_IMG_',$id)}\" title=\"{$url}\">\r\n   <img align=\"absmiddle\" src=\"{imageurl}\" border=\"0\" alt=\"{imageurl/@imageurldescription}\" />\r\n   </a>\r\n  </span>\r\n  <span class=\"srch-Title\">\r\n   <a href=\"{$url}\" id=\"{concat('CSR_',$id)}\" title=\"{$url}\">\r\n    <xsl:choose>\r\n     <xsl:when test=\"hithighlightedproperties/HHTitle[. != '']\">\r\n         <xsl:call-template name=\"HitHighlighting\">\r\n          <xsl:with-param name=\"hh\" select=\"hithighlightedproperties/HHTitle\" /> \r\n         </xsl:call-template>   \r\n     </xsl:when>\r\n     <xsl:otherwise><xsl:value-of select=\"title\"/></xsl:otherwise> \r\n    </xsl:choose>\r\n   </a>\r\n    <br/> \r\n   </span>\r\n\r\n   <xsl:choose>\r\n     <xsl:when test=\"$IsThisListScope = 'True' and contentclass[. = 'STS_ListItem_PictureLibrary'] and picturethumbnailurl[. != '']\">\r\n       <div style=\"padding-top: 2px; padding-bottom: 2px;\">\r\n        <a href=\"{$url}\" id=\"{concat('CSR_P',$id)}\" title=\"{title}\">\r\n          <img src=\"{picturethumbnailurl}\" alt=\"\" />\r\n        </a>\r\n       </div>\r\n     </xsl:when>\r\n   </xsl:choose>\r\n   <div class=\"srch-Description\">\r\n    <xsl:choose>\r\n    <xsl:when test=\"hithighlightedsummary[. != '']\">\r\n       <xsl:call-template name=\"HitHighlighting\">\r\n          <xsl:with-param name=\"hh\" select=\"hithighlightedsummary\" /> \r\n       </xsl:call-template> \r\n    </xsl:when>   \r\n     <xsl:when test=\"description[. != '']\">\r\n        <xsl:value-of select=\"description\"/>     \r\n     </xsl:when>     \r\n    </xsl:choose>\r\n    </div >\r\n    <p class=\"srch-Metadata\">\r\n    <span class=\"srch-URL\">\r\n     <a href=\"{$url}\" id=\"{concat('CSR_U_',$id)}\" title=\"{$url}\" dir=\"ltr\">      \r\n      <xsl:choose>\r\n        <xsl:when test=\"hithighlightedproperties/HHUrl[. != '']\">\r\n           <xsl:call-template name=\"HitHighlighting\">\r\n              <xsl:with-param name=\"hh\" select=\"hithighlightedproperties/HHUrl\" /> \r\n           </xsl:call-template> \r\n        </xsl:when>\r\n       <xsl:otherwise><xsl:value-of select=\"url\"/></xsl:otherwise> \r\n      </xsl:choose>\r\n     </a>\r\n    </span>           \r\n     <xsl:call-template name=\"DisplaySize\">\r\n      <xsl:with-param name=\"size\" select=\"size\" />\r\n     </xsl:call-template>     \r\n     <xsl:call-template name=\"DisplayString\">\r\n      <xsl:with-param name=\"str\" select=\"author\" /> \r\n     </xsl:call-template>  \r\n     <xsl:call-template name=\"DisplayString\">\r\n      <xsl:with-param name=\"str\" select=\"write\" />\r\n     </xsl:call-template>     \r\n     <xsl:call-template name=\"DisplayCollapsingStatusLink\">\r\n        <xsl:with-param name=\"status\" select=\"collapsingstatus\"/>\r\n        <xsl:with-param name=\"urlEncoded\" select=\"urlEncoded\"/>\r\n        <xsl:with-param name=\"id\" select=\"concat('CSR_CS_',$id)\"/>\r\n     </xsl:call-template>        \r\n    </p>\r\n</xsl:template>\r\n\r\n<xsl:template name=\"HitHighlighting\"> \r\n <xsl:param name=\"hh\" /> \r\n <xsl:apply-templates select=\"$hh\"/> \r\n</xsl:template>\r\n\r\n<xsl:template match=\"ddd\"> \r\n  &#8230;  \r\n</xsl:template> \r\n<xsl:template match=\"c0\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c1\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c2\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c3\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c4\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c5\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c6\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c7\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c8\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c9\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n\r\n\r\n<!-- The size attribute for each result is prepared here -->\r\n<xsl:template name=\"DisplaySize\">\r\n  <xsl:param name=\"size\" /> \r\n  <xsl:if test='string-length($size) &gt; 0'>       \r\n   <xsl:if test=\"number($size) &gt; 0\">\r\n   -\r\n    <xsl:choose>\r\n     <xsl:when test=\"round($size div 1024) &lt; 1\"><xsl:value-of select=\"$size\" /> Bytes</xsl:when>\r\n     <xsl:when test=\"round($size div (1024 *1024)) &lt; 1\"><xsl:value-of select=\"round($size div 1024)\" />KB</xsl:when>\r\n     <xsl:otherwise><xsl:value-of select=\"round($size div (1024 * 1024))\"/>MB</xsl:otherwise>\r\n    </xsl:choose>    \r\n   </xsl:if>\r\n  </xsl:if>\r\n</xsl:template>\r\n\r\n\r\n\r\n<!-- A generic template to display string with non 0 string length (used for author and lastmodified time -->\r\n<xsl:template name=\"DisplayString\">\r\n  <xsl:param name=\"str\" />\r\n  <xsl:if test='string-length($str) &gt; 0'>   \r\n   - \r\n   <xsl:value-of select=\"$str\" /> \r\n  </xsl:if>\r\n</xsl:template>\r\n\r\n<!-- document collapsing link setup -->\r\n<xsl:template name=\"DisplayCollapsingStatusLink\">\r\n    <xsl:param name=\"status\"/>\r\n    <xsl:param name=\"urlEncoded\"/>\r\n    <xsl:param name=\"id\"/>\r\n    <xsl:if test=\"$CollapsingStatusLink\">\r\n      <xsl:choose>\r\n          <xsl:when test=\"$status=1\">\r\n              <br/>\r\n              <xsl:variable name=\"CollapsingStatusHref\" select=\"concat(substring-before($CollapsingStatusLink, '$$COLLAPSE_PARAM$$'), 'duplicates:&quot;', $urlEncoded, '&quot;', substring-after($CollapsingStatusLink, '$$COLLAPSE_PARAM$$'))\"/>\r\n              <span class=\"srch-dup\">\r\n              [<a href=\"{$CollapsingStatusHref}\" id=\"$id\" title=\"{$CollapseDuplicatesText}\">\r\n              <xsl:value-of select=\"$CollapseDuplicatesText\"/>\r\n              </a>]\r\n              </span>\r\n          </xsl:when>\r\n      </xsl:choose>\r\n    </xsl:if>\r\n</xsl:template><!-- The \"view more results\" for fixed query -->\r\n<xsl:template name=\"DisplayMoreResultsAnchor\">\r\n  <xsl:if test=\"$MoreResultsLink\">\r\n   <a href=\"{$MoreResultsLink}\" id=\"CSR_MRL\">\r\n    <xsl:value-of select=\"$MoreResultsText\"/> \r\n    </a>\r\n   </xsl:if>\r\n</xsl:template>\r\n\r\n<xsl:template match=\"All_Results/DiscoveredDefinitions\">\r\n  <xsl:variable name=\"FoundIn\" select=\"DDFoundIn\" />\r\n  <xsl:variable name=\"DDSearchTerm\" select=\"DDSearchTerm\" />\r\n  <xsl:if test=\"$DisplayDiscoveredDefinition = 'True' and string-length($DDSearchTerm) &gt; 0\">\r\n    <script language=\"javascript\">\r\n      function ToggleDefinitionSelection()\r\n      {\r\n        var selection = document.getElementById(\"definitionSelection\");\r\n        if (selection.style.display == \"none\")\r\n        {\r\n          selection.style.display = \"inline\";\r\n        }\r\n        else\r\n        {\r\n          selection.style.display = \"none\";\r\n        }\r\n      }\r\n    </script> \r\n    <div>\r\n      <a href=\"#\" onclick=\"ToggleDefinitionSelection(); return false;\">\r\n        <xsl:value-of select=\"$DefinitionIntro\" /><b><xsl:value-of select=\"$DDSearchTerm\"/></b></a>\r\n      <div id=\"definitionSelection\" class=\"srch-Description\" style=\"display:none;\">\r\n        <xsl:for-each select=\"DDefinitions/DDefinition\">\r\n          <br/>\r\n          <xsl:variable name=\"DDUrl\" select=\"DDUrl\" />\r\n          <xsl:value-of select=\"DDStart\"/>\r\n          <b>\r\n            <xsl:value-of select=\"DDBold\"/>\r\n          </b>\r\n          <xsl:value-of select=\"DDEnd\"/>\r\n          <br/>\r\n          <xsl:value-of select=\"$FoundIn\"/>\r\n          <a href=\"{$DDUrl}\">\r\n          <xsl:value-of select=\"DDTitle\"/> \r\n          </a>\r\n        </xsl:for-each>\r\n      </div>\r\n    </div>\r\n  </xsl:if>   \r\n</xsl:template>\r\n\r\n<!-- XSL transformation starts here -->\r\n<xsl:template match=\"/\">\r\n  <xsl:if test=\"$AlertMeLink\">  \r\n   <input type=\"hidden\" name=\"P_Query\" />\r\n   <input type=\"hidden\" name=\"P_LastNotificationTime\" />\r\n  </xsl:if>\r\n  <xsl:choose>\r\n   <xsl:when test=\"$IsNoKeyword = 'True'\" >\r\n    <xsl:call-template name=\"dvt_1.noKeyword\" />\r\n   </xsl:when>\r\n   <xsl:when test=\"$ShowMessage = 'True'\">\r\n     <xsl:call-template name=\"dvt_1.empty\" />\r\n   </xsl:when>\r\n   <xsl:otherwise>\r\n    <xsl:call-template name=\"dvt_1.body\"/>      \r\n   </xsl:otherwise>\r\n  </xsl:choose>\r\n</xsl:template> \r\n\r\n<!-- End of Stylesheet -->\r\n</xsl:stylesheet>\r\n        ";

	internal virtual string V3_S2_SAWP_XSL => "\r\n<xsl:stylesheet version=\"1.0\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" >\r\n<xsl:param name=\"ResultsBy\" />\r\n<xsl:param name=\"ViewByUrl\" />\r\n<xsl:param name=\"ViewByValue\" />\r\n<xsl:param name=\"IsNoKeyword\" />\r\n<xsl:param name=\"ShowActionLinks\" />\r\n<xsl:param name=\"AlertMeLink\" />\r\n<xsl:param name=\"AlertMeText\" />\r\n<xsl:param name=\"SrchRSSText\" />\r\n<xsl:param name=\"SrchRSSLink\" />\r\n<!-- When empty result set is returned from search -->\r\n<xsl:template name=\"dvt_1.empty\">\r\n<div class=\"srch-sort-right\">\r\n<xsl:if test=\"$AlertMeLink and $ShowActionLinks\">\r\n<span class=\"srch-alertme\" > <a href =\"{$AlertMeLink}\" id=\"CSR_AM1\" title=\"{$AlertMeText}\"><img style=\"vertical-align: middle;\" src=\"/_layouts/images/bell.gif\" border=\"0\" alt=\"\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$AlertMeText\" /></a>\r\n</span>\r\n</xsl:if>\r\n<xsl:if test=\"$SrchRSSLink and $ShowActionLinks\">\r\n<xsl:if test=\"$AlertMeLink\"> | </xsl:if>\r\n<a type=\"application/rss+xml\" href =\"{$SrchRSSLink}\" title=\"{$SrchRSSText}\" id=\"SRCHRSSI\"><img style=\"vertical-align: middle;\" border=\"0\" src=\"/_layouts/images/rss.gif\" alt=\"\"/></a><span class=\"srch-alertme\" ><a type=\"application/rss+xml\" href =\"{$SrchRSSLink}\" title=\"{$SrchRSSText}\" id=\"SRCHRSSL\"><xsl:value-of select=\"$SrchRSSText\"/></a></span>\r\n</xsl:if>\r\n</div>\r\n</xsl:template>\r\n<!-- Main body template. Sets the Results view (Relevance or date) options -->\r\n<xsl:template name=\"dvt_1.body\">\r\n<div>\r\n<xsl:if test=\"$ShowActionLinks\">\r\n<div class=\"srch-sort-right\">\r\n<xsl:value-of select=\"$ResultsBy\" />\r\n<xsl:if test=\"$ViewByUrl\"> | <a href =\"{$ViewByUrl}\" id=\"CSR_RV\" title=\"{$ViewByValue}\"><xsl:value-of select=\"$ViewByValue\" /></a>\r\n</xsl:if>\r\n<xsl:if test=\"$AlertMeLink\"> | \r\n<span class=\"srch-alertme\" > <a href =\"{$AlertMeLink}\" id=\"CSR_AM2\" title=\"{$AlertMeText}\"><img style=\"vertical-align: middle;\" src=\"/_layouts/images/bell.gif\" border=\"0\" alt=\"\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$AlertMeText\" /></a>\r\n</span>\r\n</xsl:if>\r\n<xsl:if test=\"$SrchRSSLink\">| <a type=\"application/rss+xml\" href =\"{$SrchRSSLink}\" title=\"{$SrchRSSText}\" id=\"SRCHRSSI\"><img style=\"vertical-align: middle;\" border=\"0\" src=\"/_layouts/images/rss.gif\" alt=\"\"/></a><span class=\"srch-alertme\" ><a type=\"application/rss+xml\" href =\"{$SrchRSSLink}\" title=\"{$SrchRSSText}\" id=\"SRCHRSSL\"><xsl:value-of select=\"$SrchRSSText\"/></a></span>\r\n</xsl:if>\r\n</div>\r\n</xsl:if>\r\n</div>\r\n</xsl:template>\r\n<xsl:template match=\"/\">\r\n<xsl:variable name=\"Rows\" select=\"/All_Results/Result\" />\r\n<xsl:variable name=\"RowCount\" select=\"count($Rows)\" />\r\n<xsl:variable name=\"IsEmpty\" select=\"$RowCount = 0\" />\r\n<xsl:if test=\"$AlertMeLink\"><input type=\"hidden\" name=\"P_Query\" /><input type=\"hidden\" name=\"P_LastNotificationTime\" />\r\n</xsl:if>\r\n<xsl:call-template name=\"dvt_1.body\"/>\r\n</xsl:template>\r\n<!-- End of Stylesheet --></xsl:stylesheet>\r\n        ";

	internal virtual string V3_O12_CRWP_XSL => "\r\n<xsl:stylesheet version=\"1.0\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" >\r\n<xsl:param name=\"ResultsBy\" />\r\n<xsl:param name=\"ViewByUrl\" />\r\n<xsl:param name=\"ViewByValue\" />\r\n<xsl:param name=\"IsNoKeyword\" />\r\n<xsl:param name=\"IsFixedQuery\" />\r\n<xsl:param name=\"ShowActionLinks\" />\r\n<xsl:param name=\"MoreResultsText\" />\r\n<xsl:param name=\"MoreResultsLink\" />\r\n<xsl:param name=\"CollapsingStatusLink\" />\r\n<xsl:param name=\"CollapseDuplicatesText\" />\r\n<xsl:param name=\"AlertMeLink\" />\r\n<xsl:param name=\"AlertMeText\" />\r\n<xsl:param name=\"SrchRSSText\" />\r\n<xsl:param name=\"SrchRSSLink\" />\r\n<xsl:param name=\"ShowMessage\" />\r\n<xsl:param name=\"IsThisListScope\" />\r\n<xsl:param name=\"DisplayDiscoveredDefinition\" select=\"True\" />\r\n<xsl:param name=\"NoFixedQuery\" />\r\n<xsl:param name=\"NoKeyword\" />\r\n<xsl:param name=\"NoResults\" />\r\n<xsl:param name=\"NoResults1\" />\r\n<xsl:param name=\"NoResults2\" />\r\n<xsl:param name=\"NoResults3\" />\r\n<xsl:param name=\"NoResults4\" />\r\n<xsl:param name=\"DefinitionIntro\" />\r\n\r\n<!-- When there is keywory to issue the search -->\r\n<xsl:template name=\"dvt_1.noKeyword\">\r\n  <span class=\"srch-description\">\r\n  <xsl:choose>\r\n  <xsl:when test=\"$IsFixedQuery\">\r\n      <xsl:value-of select=\"$NoFixedQuery\" />\r\n  </xsl:when>\r\n   <xsl:otherwise>\r\n      <xsl:value-of select=\"$NoKeyword\" />\r\n   </xsl:otherwise>\r\n  </xsl:choose>\r\n  </span>       \r\n</xsl:template>\r\n\r\n\r\n<!-- When empty result set is returned from search -->\r\n<xsl:template name=\"dvt_1.empty\">\r\n <div class=\"srch-sort\">\r\n  <xsl:if test=\"$AlertMeLink and $ShowActionLinks\">  \r\n    <span class=\"srch-alertme\" > <a href =\"{$AlertMeLink}\" id=\"CSR_AM1\" title=\"{$AlertMeText}\"><img style=\"vertical-align: middle;\" src=\"/_layouts/images/bell.gif\" alt=\"\" border=\"0\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$AlertMeText\" /></a>\r\n    </span>\r\n  </xsl:if>\r\n\r\n  <xsl:if test=\"string-length($SrchRSSLink) &gt; 0 and $ShowActionLinks\">     \r\n   <xsl:if test=\"$AlertMeLink\">  \r\n    |\r\n   </xsl:if>\r\n   <a type=\"application/rss+xml\" href =\"{$SrchRSSLink}\" title=\"{$SrchRSSText}\" id=\"SRCHRSSL\"><img style=\"vertical-align: middle;\" border=\"0\" src=\"/_layouts/images/rss.gif\" alt=\"\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$SrchRSSText\"/></a>\r\n  </xsl:if>\r\n </div>\r\n <br/> <br/>\r\n\r\n  <span class=\"srch-description\" id=\"CSR_NO_RESULTS\">\r\n   <xsl:value-of select=\"$NoResults\" />\r\n\r\n    <ol>\r\n    <li><xsl:value-of select=\"$NoResults1\" /></li>\r\n    <li><xsl:value-of select=\"$NoResults2\" /></li>\r\n    <li><xsl:value-of select=\"$NoResults3\" /></li>\r\n    <li><xsl:value-of select=\"$NoResults4\" /></li>\r\n    </ol>\r\n  </span>\r\n</xsl:template>\r\n\r\n\r\n<!-- Main body template. Sets the Results view (Relevance or date) options -->\r\n<xsl:template name=\"dvt_1.body\">\r\n  <div class=\"srch-results\">\r\n  <xsl:if test=\"$ShowActionLinks\">\r\n  <div class=\"srch-sort\"> <xsl:value-of select=\"$ResultsBy\" /> \r\n   <xsl:if test=\"$ViewByUrl\">  \r\n     | \r\n    <a href =\"{$ViewByUrl}\" id=\"CSR_RV\" title=\"{$ViewByValue}\">              \r\n     <xsl:value-of select=\"$ViewByValue\" />\r\n    </a>  \r\n   </xsl:if>\r\n   <xsl:if test=\"$AlertMeLink\">  \r\n     | \r\n    <span class=\"srch-alertme\" > <a href =\"{$AlertMeLink}\" id=\"CSR_AM2\" title=\"{$AlertMeText}\"><img style=\"vertical-align: middle;\" src=\"/_layouts/images/bell.gif\" alt=\"\" border=\"0\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$AlertMeText\" /></a>\r\n    </span>\r\n   </xsl:if>\r\n   <xsl:if test=\"string-length($SrchRSSLink) &gt; 0\">  \r\n     | \r\n     <a type=\"application/rss+xml\" href =\"{$SrchRSSLink}\" title=\"{$SrchRSSText}\" id=\"SRCHRSSL\"><img style=\"vertical-align: middle;\" border=\"0\" src=\"/_layouts/images/rss.gif\" alt=\"\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$SrchRSSText\"/></a>\r\n   </xsl:if>\r\n  </div>\r\n  <br /><br />\r\n  </xsl:if>\r\n  <xsl:apply-templates />\r\n\r\n  </div>  \r\n  <xsl:call-template name=\"DisplayMoreResultsAnchor\" />\r\n</xsl:template><!-- This template is called for each result -->\r\n<xsl:template match=\"Result\"> \r\n  <xsl:variable name=\"id\" select=\"id\"/>\r\n  <xsl:variable name=\"url\" select=\"url\"/>\r\n  <span class=\"srch-Icon\"> \r\n   <a href=\"{$url}\" id=\"{concat('CSR_IMG_',$id)}\" title=\"{$url}\">\r\n   <img align=\"absmiddle\" src=\"{imageurl}\" border=\"0\" alt=\"{imageurl/@imageurldescription}\" />\r\n   </a>\r\n  </span>\r\n  <span class=\"srch-Title\">\r\n   <a href=\"{$url}\" id=\"{concat('CSR_',$id)}\" title=\"{$url}\">\r\n    <xsl:choose>\r\n     <xsl:when test=\"hithighlightedproperties/HHTitle[. != '']\">\r\n         <xsl:call-template name=\"HitHighlighting\">\r\n          <xsl:with-param name=\"hh\" select=\"hithighlightedproperties/HHTitle\" /> \r\n         </xsl:call-template>   \r\n     </xsl:when>\r\n     <xsl:otherwise><xsl:value-of select=\"title\"/></xsl:otherwise> \r\n    </xsl:choose>\r\n   </a>\r\n    <br/> \r\n   </span>\r\n\r\n   <xsl:choose>\r\n     <xsl:when test=\"$IsThisListScope = 'True' and contentclass[. = 'STS_ListItem_PictureLibrary'] and picturethumbnailurl[. != '']\">\r\n       <div style=\"padding-top: 2px; padding-bottom: 2px;\">\r\n        <a href=\"{$url}\" id=\"{concat('CSR_P',$id)}\" title=\"{title}\">\r\n          <img src=\"{picturethumbnailurl}\" alt=\"\" />\r\n        </a>\r\n       </div>\r\n     </xsl:when>\r\n   </xsl:choose>\r\n   <div class=\"srch-Description\">\r\n    <xsl:choose>\r\n    <xsl:when test=\"hithighlightedsummary[. != '']\">\r\n       <xsl:call-template name=\"HitHighlighting\">\r\n          <xsl:with-param name=\"hh\" select=\"hithighlightedsummary\" /> \r\n       </xsl:call-template> \r\n    </xsl:when>   \r\n     <xsl:when test=\"description[. != '']\">\r\n        <xsl:value-of select=\"description\"/>     \r\n     </xsl:when>     \r\n    </xsl:choose>\r\n    </div >\r\n    <p class=\"srch-Metadata\">\r\n    <span class=\"srch-URL\">\r\n     <a href=\"{$url}\" id=\"{concat('CSR_U_',$id)}\" title=\"{$url}\" dir=\"ltr\">      \r\n      <xsl:choose>\r\n        <xsl:when test=\"hithighlightedproperties/HHUrl[. != '']\">\r\n           <xsl:call-template name=\"HitHighlighting\">\r\n              <xsl:with-param name=\"hh\" select=\"hithighlightedproperties/HHUrl\" /> \r\n           </xsl:call-template> \r\n        </xsl:when>\r\n       <xsl:otherwise><xsl:value-of select=\"url\"/></xsl:otherwise> \r\n      </xsl:choose>\r\n     </a>\r\n    </span>           \r\n     <xsl:call-template name=\"DisplaySize\">\r\n      <xsl:with-param name=\"size\" select=\"size\" />\r\n     </xsl:call-template>     \r\n     <xsl:call-template name=\"DisplayString\">\r\n      <xsl:with-param name=\"str\" select=\"author\" /> \r\n     </xsl:call-template>  \r\n     <xsl:call-template name=\"DisplayString\">\r\n      <xsl:with-param name=\"str\" select=\"write\" />\r\n     </xsl:call-template>     \r\n     <xsl:call-template name=\"DisplayCollapsingStatusLink\">\r\n        <xsl:with-param name=\"status\" select=\"collapsingstatus\"/>\r\n        <xsl:with-param name=\"urlEncoded\" select=\"urlEncoded\"/>\r\n        <xsl:with-param name=\"id\" select=\"concat('CSR_CS_',$id)\"/>\r\n     </xsl:call-template>        \r\n    </p>\r\n</xsl:template>\r\n\r\n<xsl:template name=\"HitHighlighting\"> \r\n <xsl:param name=\"hh\" /> \r\n <xsl:apply-templates select=\"$hh\"/> \r\n</xsl:template>\r\n\r\n<xsl:template match=\"ddd\"> \r\n  &#8230;  \r\n</xsl:template> \r\n<xsl:template match=\"c0\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c1\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c2\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c3\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c4\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c5\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c6\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c7\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c8\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n<xsl:template match=\"c9\"> \r\n    <b><xsl:value-of select=\".\"/></b>\r\n</xsl:template> \r\n\r\n\r\n<!-- The size attribute for each result is prepared here -->\r\n<xsl:template name=\"DisplaySize\">\r\n  <xsl:param name=\"size\" /> \r\n  <xsl:if test='string-length($size) &gt; 0'>       \r\n   <xsl:if test=\"number($size) &gt; 0\">\r\n   -\r\n    <xsl:choose>\r\n     <xsl:when test=\"round($size div 1024) &lt; 1\"><xsl:value-of select=\"$size\" /> Bytes</xsl:when>\r\n     <xsl:when test=\"round($size div (1024 *1024)) &lt; 1\"><xsl:value-of select=\"round($size div 1024)\" />KB</xsl:when>\r\n     <xsl:otherwise><xsl:value-of select=\"round($size div (1024 * 1024))\"/>MB</xsl:otherwise>\r\n    </xsl:choose>    \r\n   </xsl:if>\r\n  </xsl:if>\r\n</xsl:template>\r\n\r\n\r\n\r\n<!-- A generic template to display string with non 0 string length (used for author and lastmodified time -->\r\n<xsl:template name=\"DisplayString\">\r\n  <xsl:param name=\"str\" />\r\n  <xsl:if test='string-length($str) &gt; 0'>   \r\n   - \r\n   <xsl:value-of select=\"$str\" /> \r\n  </xsl:if>\r\n</xsl:template>\r\n\r\n<!-- document collapsing link setup -->\r\n<xsl:template name=\"DisplayCollapsingStatusLink\">\r\n    <xsl:param name=\"status\"/>\r\n    <xsl:param name=\"urlEncoded\"/>\r\n    <xsl:param name=\"id\"/>\r\n    <xsl:if test=\"$CollapsingStatusLink\">\r\n      <xsl:choose>\r\n          <xsl:when test=\"$status=1\">\r\n              <br/>\r\n              <xsl:variable name=\"CollapsingStatusHref\" select=\"concat(substring-before($CollapsingStatusLink, '$$COLLAPSE_PARAM$$'), 'duplicates:&quot;', $urlEncoded, '&quot;', substring-after($CollapsingStatusLink, '$$COLLAPSE_PARAM$$'))\"/>\r\n              <span class=\"srch-dup\">\r\n              [<a href=\"{$CollapsingStatusHref}\" id=\"$id\" title=\"{$CollapseDuplicatesText}\">\r\n              <xsl:value-of select=\"$CollapseDuplicatesText\"/>\r\n              </a>]\r\n              </span>\r\n          </xsl:when>\r\n      </xsl:choose>\r\n    </xsl:if>\r\n</xsl:template><!-- The \"view more results\" for fixed query -->\r\n<xsl:template name=\"DisplayMoreResultsAnchor\">\r\n  <xsl:if test=\"$MoreResultsLink\">\r\n   <a href=\"{$MoreResultsLink}\" id=\"CSR_MRL\">\r\n    <xsl:value-of select=\"$MoreResultsText\"/> \r\n    </a>\r\n   </xsl:if>\r\n</xsl:template>\r\n\r\n<xsl:template match=\"All_Results/DiscoveredDefinitions\">\r\n  <xsl:variable name=\"FoundIn\" select=\"DDFoundIn\" />\r\n  <xsl:variable name=\"DDSearchTerm\" select=\"DDSearchTerm\" />\r\n  <xsl:if test=\"$DisplayDiscoveredDefinition = 'True' and string-length($DDSearchTerm) &gt; 0\">\r\n    <script language=\"javascript\">\r\n      function ToggleDefinitionSelection()\r\n      {\r\n        var selection = document.getElementById(\"definitionSelection\");\r\n        if (selection.style.display == \"none\")\r\n        {\r\n          selection.style.display = \"inline\";\r\n        }\r\n        else\r\n        {\r\n          selection.style.display = \"none\";\r\n        }\r\n      }\r\n    </script> \r\n    <div>\r\n      <a href=\"#\" onclick=\"ToggleDefinitionSelection(); return false;\">\r\n        <xsl:value-of select=\"$DefinitionIntro\" /><b><xsl:value-of select=\"$DDSearchTerm\"/></b></a>\r\n      <div id=\"definitionSelection\" class=\"srch-Description\" style=\"display:none;\">\r\n        <xsl:for-each select=\"DDefinitions/DDefinition\">\r\n          <br/>\r\n          <xsl:variable name=\"DDUrl\" select=\"DDUrl\" />\r\n          <xsl:value-of select=\"DDStart\"/>\r\n          <b>\r\n            <xsl:value-of select=\"DDBold\"/>\r\n          </b>\r\n          <xsl:value-of select=\"DDEnd\"/>\r\n          <br/>\r\n          <xsl:value-of select=\"$FoundIn\"/>\r\n          <a href=\"{$DDUrl}\">\r\n          <xsl:value-of select=\"DDTitle\"/> \r\n          </a>\r\n        </xsl:for-each>\r\n      </div>\r\n    </div>\r\n  </xsl:if>   \r\n</xsl:template>\r\n\r\n<!-- XSL transformation starts here -->\r\n<xsl:template match=\"/\">\r\n  <xsl:if test=\"$AlertMeLink\">  \r\n   <input type=\"hidden\" name=\"P_Query\" />\r\n   <input type=\"hidden\" name=\"P_LastNotificationTime\" />\r\n  </xsl:if>\r\n  <xsl:choose>\r\n   <xsl:when test=\"$IsNoKeyword = 'True'\" >\r\n    <xsl:call-template name=\"dvt_1.noKeyword\" />\r\n   </xsl:when>\r\n   <xsl:when test=\"$ShowMessage = 'True'\">\r\n     <xsl:call-template name=\"dvt_1.empty\" />\r\n   </xsl:when>\r\n   <xsl:otherwise>\r\n    <xsl:call-template name=\"dvt_1.body\"/>      \r\n   </xsl:otherwise>\r\n  </xsl:choose>\r\n</xsl:template> \r\n\r\n<!-- End of Stylesheet -->\r\n</xsl:stylesheet>\r\n        ";

	internal virtual string V3_O12_SAWP_XSL => "\r\n<xsl:stylesheet version=\"1.0\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\" >\r\n<xsl:param name=\"ResultsBy\" />\r\n<xsl:param name=\"ViewByUrl\" />\r\n<xsl:param name=\"ViewByValue\" />\r\n<xsl:param name=\"IsNoKeyword\" />\r\n<xsl:param name=\"ShowActionLinks\" />\r\n<xsl:param name=\"AlertMeLink\" />\r\n<xsl:param name=\"AlertMeText\" />\r\n<xsl:param name=\"SrchRSSText\" />\r\n<xsl:param name=\"SrchRSSLink\" />\r\n<!-- When empty result set is returned from search -->\r\n<xsl:template name=\"dvt_1.empty\">\r\n<div class=\"srch-sort-right\">\r\n<xsl:if test=\"$AlertMeLink and $ShowActionLinks\">\r\n<span class=\"srch-alertme\" > <a href =\"{$AlertMeLink}\" id=\"CSR_AM1\" title=\"{$AlertMeText}\"><img style=\"vertical-align: middle;\" src=\"/_layouts/images/bell.gif\" border=\"0\" alt=\"\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$AlertMeText\" /></a>\r\n</span>\r\n</xsl:if>\r\n<xsl:if test=\"$SrchRSSLink and $ShowActionLinks\">\r\n<xsl:if test=\"$AlertMeLink\"> | </xsl:if>\r\n<a type=\"application/rss+xml\" href =\"{$SrchRSSLink}\" title=\"{$SrchRSSText}\" id=\"SRCHRSSL\"><img style=\"vertical-align: middle;\" border=\"0\" src=\"/_layouts/images/rss.gif\" alt=\"\"/> <xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text> <xsl:value-of select=\"$SrchRSSText\"/></a>\r\n</xsl:if>\r\n</div>\r\n</xsl:template>\r\n<!-- Main body template. Sets the Results view (Relevance or date) options -->\r\n<xsl:template name=\"dvt_1.body\">\r\n<div>\r\n<xsl:if test=\"$ShowActionLinks\">\r\n<div class=\"srch-sort-right\">\r\n<xsl:value-of select=\"$ResultsBy\" />\r\n<xsl:if test=\"$ViewByUrl\"> | <a href =\"{$ViewByUrl}\" id=\"CSR_RV\" title=\"{$ViewByValue}\"><xsl:value-of select=\"$ViewByValue\" /></a>\r\n</xsl:if>\r\n<xsl:if test=\"$AlertMeLink\"> |\r\n<span class=\"srch-alertme\" > <a href =\"{$AlertMeLink}\" id=\"CSR_AM2\" title=\"{$AlertMeText}\"><img style=\"vertical-align: middle;\" src=\"/_layouts/images/bell.gif\" border=\"0\" alt=\"\"/><xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text><xsl:value-of select=\"$AlertMeText\" /></a>\r\n</span>\r\n</xsl:if>\r\n<xsl:if test=\"$SrchRSSLink\">| <a type=\"application/rss+xml\" href =\"{$SrchRSSLink}\" title=\"{$SrchRSSText}\" id=\"SRCHRSSL\"><img style=\"vertical-align: middle;\" border=\"0\" src=\"/_layouts/images/rss.gif\" alt=\"\"/> <xsl:text disable-output-escaping=\"yes\">&amp;nbsp;</xsl:text> <xsl:value-of select=\"$SrchRSSText\"/></a>\r\n</xsl:if>\r\n</div>\r\n</xsl:if>\r\n</div>\r\n</xsl:template>\r\n<xsl:template match=\"/\">\r\n<xsl:variable name=\"Rows\" select=\"/All_Results/Result\" />\r\n<xsl:variable name=\"RowCount\" select=\"count($Rows)\" />\r\n<xsl:variable name=\"IsEmpty\" select=\"$RowCount = 0\" />\r\n<xsl:if test=\"$AlertMeLink\"><input type=\"hidden\" name=\"P_Query\" /><input type=\"hidden\" name=\"P_LastNotificationTime\" />\r\n</xsl:if>\r\n<xsl:call-template name=\"dvt_1.body\"/>\r\n</xsl:template>\r\n<!-- End of Stylesheet --></xsl:stylesheet>\r\n        ";

	internal virtual StringCollection DefaultSelectProperties => Microsoft.Office.Server.Search.Query.Configuration.Properties;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override bool ShouldToolPartShowDataSourceID => false;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override bool ShouldToolPartShowParameterBindings => false;

	private string EffectiveLocation
	{
		get
		{
			if (!string.IsNullOrEmpty(Location))
			{
				return Location;
			}
			return DefaultSearchLocation;
		}
	}

	protected override ToolPart ToolPart => new Microsoft.Office.Server.Search.WebControls.CoreResultsToolPart(ShowActionLinks);

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.CoreResultsWebPart" /> class.</summary>
	[SharePointPermission(SecurityAction.Assert, ObjectModel = true)]
	public CoreResultsWebPart()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override string LoadResource(string strId)
	{
		string stringByStringId = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetStringByStringId(strId);
		if (stringByStringId != null)
		{
			return stringByStringId;
		}
		return base.LoadResource(strId);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override ToolPart[] GetToolParts()
	{
		ToolPart[] toolParts = base.GetToolParts();
		if (ShowActionLinks && !ShowSearchResults)
		{
			if (toolParts == null)
			{
				return new ToolPart[1] { ToolPart };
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
			num -= num2;
			ToolPart[] array2 = new ToolPart[num];
			int j = 0;
			int num3 = 0;
			for (; j < array.Length; j++)
			{
				if (array[j] != null)
				{
					array2[num3++] = array[j];
				}
			}
			return array2;
		}
		if (toolParts != null && toolParts.Length == 4)
		{
			ToolPart toolPart = toolParts[1];
			toolParts[1] = toolParts[3];
			toolParts[3] = toolParts[2];
			toolParts[2] = toolPart;
		}
		return toolParts;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[Obsolete("CoreResultsWebPart does not support SearchResultHiddenObject anymore. This is mantained to not break existing code.")]
	protected virtual void SetPropertiesOnHiddenObject()
	{
	}

	private void SetPropertiesOnQueryReader()
	{
		if (ShowActionLinks && !ShowSearchResults)
		{
			LocationConfigurationCollection locationConfigurations = Microsoft.Office.Server.Search.Administration.LocationCacheManager.GetLocationCache((SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current), forceRefresh: false).LocationConfigurations;
			LocationConfiguration configuration = null;
			locationConfigurations.TryGetLocationConfigurationByInternalName(EffectiveLocation, out configuration);
			if (configuration != null && configuration.Type == LocationType.FASTSearch)
			{
				if (resultSorting == null)
				{
					resultSorting = ResultSorting.GetResultSorting(SortXml);
				}
				SetDefaultDynamicSorting(queryReader, resultSorting);
			}
			return;
		}
		ValidateColumnsXml(base.PropertiesToRetrieve);
		if (string.IsNullOrEmpty(queryReader.RankingModelID) && !string.IsNullOrEmpty(base.DefaultRankingModelID))
		{
			queryReader.RankingModelID = base.DefaultRankingModelID;
		}
		if (queryReader.StartAt > HighestResultPage * base.ResultsPerPage)
		{
			string text = string.Format(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_Config), HighestResultPage * base.ResultsPerPage, queryReader.StartAt);
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, text);
			bIsSrhdcError = true;
			throw new Microsoft.Office.Server.Search.WebControls.SrhdcException(text, 0);
		}
		if (string.IsNullOrEmpty(queryReader.Scope))
		{
			if (string.IsNullOrEmpty(_Scope))
			{
				if (ScopeID >= 0)
				{
					queryReader.Scope = Microsoft.Office.Server.Search.WebControls.SearchCommon.GetScopeNameByScopeID(ScopeID);
				}
			}
			else
			{
				queryReader.Scope = _Scope;
			}
		}
		if (!string.IsNullOrEmpty(base.FixedQuery) && QueryNumber != QueryId.Query1)
		{
			queryReader.FixedQuery = base.FixedQuery;
		}
	}

	private void TryUpgradeXsl()
	{
		SharedPropertiesVersion = 4;
		ULS.SendTraceTag(1701327973u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "CoreResultsWebpart: oninit for xsl upgrade");
		SPContext current = SPContext.Current;
		if (current == null)
		{
			throw new ArgumentNullException("SPContext.Current");
		}
		int uIVersion = current.Web.UIVersion;
		string[] oldValues = new string[2] { V3_S2_CRWP_XSL, V3_O12_CRWP_XSL };
		string[] oldValues2 = new string[2] { V3_S2_SAWP_XSL, V3_O12_SAWP_XSL };
		if (string.IsNullOrEmpty(Xsl))
		{
			if (uIVersion == 3)
			{
				base.UseLocationVisualization = false;
				if (ShowSearchResults)
				{
					Xsl = V3_S2_CRWP_XSL;
				}
				else
				{
					Xsl = V3_S2_SAWP_XSL;
				}
			}
			ULS.SendTraceTag(1701327974u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "CoreResultsWebpart: Xsl is NUll or Empty");
		}
		else if (ShowSearchResults && !Microsoft.Office.Server.Search.WebControls.VisualUpgrade.IsCustomizedVisualization(Xsl, oldValues))
		{
			if (uIVersion == 3)
			{
				base.UseLocationVisualization = false;
				Xsl = V3_S2_CRWP_XSL;
			}
			ULS.SendTraceTag(1701327975u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "CoreResultsWebpart: core results web part. The xsl is the same as O12 OOB");
		}
		else if (!ShowSearchResults && !Microsoft.Office.Server.Search.WebControls.VisualUpgrade.IsCustomizedVisualization(Xsl, oldValues2))
		{
			if (uIVersion == 3)
			{
				base.UseLocationVisualization = false;
				Xsl = V3_S2_SAWP_XSL;
			}
			ULS.SendTraceTag(1701327976u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "CoreResultsWebpart: actions link web part. The xsl is the same as O12 OOB");
		}
		else
		{
			base.UseLocationVisualization = false;
			ULS.SendTraceTag(1701327977u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "CoreResultsWebpart: XSL is different from previous version's OOB value. Do not force upgrade to new visual.");
		}
		if (base.WebPartManager is SPWebPartManager sPWebPartManager && sPWebPartManager.GetPermissions(this) == Permissions.AllProperties)
		{
			SetPersonalizationDirty();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override void OnInit(EventArgs e)
	{
		string name = Title + " OnInit";
		using (new SPMonitoredScope(name))
		{
			try
			{
				DateTime now = DateTime.Now;
				WebpartTypeName = GetType().Name;
				if (ShowActionLinks && !ShowSearchResults)
				{
					WebpartTypeName = "ActionLinks";
				}
				if (string.IsNullOrEmpty(base.SampleData) && ShowSearchResults)
				{
					base.SampleData = $"\r\n<All_Results>\r\n  <Result>\r\n    <workid>1</workid>\r\n    <rank>222</rank>\r\n    <title>{Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_SampleData_Title)}</title>\r\n    <author>{Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_SampleData_Author)}</author>\r\n    <size>1025</size>\r\n    <sitename>http://www.sample.com</sitename>\r\n    <url>http://www.sample.com/folder/document.aspx</url>\r\n    <imageurl>/_layouts/images/aspx16.gif</imageurl>\r\n    <description>{Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_SampleData_Description)}</description>\r\n    <write>{Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_SampleData_LastModified)}</write>\r\n  </Result>\r\n</All_Results>\r\n";
				}
				qdra = SharedQueryManager.GetInstance(Page, QueryNumber).QueryManager;
				queryReader = Microsoft.Office.Server.Search.WebControls.KeywordQueryReader.GetInstance(Page, QueryNumber);
				SetPropertiesOnQueryReader();
				if (!base.DesignMode && Page.Cache["SEARCHCACHE_KEY_ITEMIconsList"] == null)
				{
					Microsoft.Office.Server.Search.WebControls.SearchCommon.LoadIconNamesInCache(Page.Cache);
				}
				bForceOnInit = false;
				strUniqueNamePrefix = "S" + Microsoft.Office.Server.Search.WebControls.SearchWPCommon.HashString(UniqueID) + "_";
				if (string.IsNullOrEmpty(base.PropertiesToRetrieve))
				{
					StringCollection stringCollection = DefaultSelectProperties;
					if (EffectiveLocation.Equals("FASTSearch"))
					{
						stringCollection = Microsoft.Office.Server.Search.Query.Configuration.FASTSearchProperties;
					}
					StringBuilder stringBuilder = new StringBuilder();
					stringBuilder.Append("<root xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\"><Columns>");
					StringEnumerator enumerator = stringCollection.GetEnumerator();
					try
					{
						while (enumerator.MoveNext())
						{
							string current = enumerator.Current;
							stringBuilder.Append("<Column Name=\"");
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
					stringBuilder.Append("</Columns></root>");
					base.PropertiesToRetrieve = stringBuilder.ToString();
				}
				strCreateAlertMeFunc = PrefixPartSpecificID("CreateAlertMeLink");
				base.OnInit(e);
				if (SharedPropertiesVersion < 4)
				{
					TryUpgradeXsl();
				}
				if (qdra != null)
				{
					qdra.TraceLog.Report(this, WebpartTypeName + "::OnInit", DateTime.Now - now);
				}
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, base.ShowMessages));
				bIsSrhdcError = true;
				errorId = ex.ErrorCode;
				if (ex.InnerException != null)
				{
					_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1718434145u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "CoreResultsWebPart::OnInit: Exception initializing: {0}", ex2);
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, base.ShowMessages));
			}
		}
	}

	private void SetDefaultDynamicSorting(Microsoft.Office.Server.Search.WebControls.KeywordQueryReader qr, ResultSorting rs)
	{
		string currentSort = "";
		bool ascendingSort = true;
		FillSorting(qr, ref currentSort, ref ascendingSort, rs);
		if (!string.IsNullOrEmpty(currentSort))
		{
			string text = "";
			text = ((!ascendingSort) ? ("-" + currentSort) : ("+" + currentSort));
			qdra.DefaultFASTSearchSort = text;
		}
	}

	protected override void SetQueryInfoValues()
	{
		base.SetQueryInfoValues();
		if (!(DataSource is CoreResultsDatasource coreResultsDatasource) || base.QueryInfo == null)
		{
			ULS.SendTraceTag(1684942903u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Data source is null. Setting ShouldLogQuery to false");
			base.ShouldLogQuery = false;
			return;
		}
		if (string.IsNullOrEmpty(coreResultsDatasource.Location))
		{
			ULS.SendTraceTag(1684942904u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Location is null or empty. Setting ShouldLogQuery to false");
			base.ShouldLogQuery = false;
		}
		base.QueryInfo.Location = coreResultsDatasource.Location;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override void OnPreRender(EventArgs e)
	{
		string name = Title + " OnPreRender";
		using (new SPMonitoredScope(name))
		{
			try
			{
				DateTime now = DateTime.Now;
				EnsureChildControls();
				ThrowIfInternalException();
				if (bIsSrhdcError)
				{
					return;
				}
				if (_DisplayAlertMeLink && _showActionLinks)
				{
					string scriptLiteralToEncode = null;
					string text = null;
					text = queryReader.Keywords;
					Location location = null;
					Microsoft.Office.Server.Search.Query.FullResultLocationList fullResultLocationList = null;
					foreach (LocationList item in qdra)
					{
						if (item is Microsoft.Office.Server.Search.Query.FullResultLocationList)
						{
							fullResultLocationList = (Microsoft.Office.Server.Search.Query.FullResultLocationList)item;
							if (fullResultLocationList != null && fullResultLocationList.Count == 1)
							{
								location = fullResultLocationList[0];
							}
							break;
						}
					}
					if (location != null && location.Config.Type == LocationType.LocalSharepoint)
					{
						qdra.SendRequest(fullResultLocationList, fullResultLocationList.ItemsPerPage);
						scriptLiteralToEncode = ((SharePointSearchRuntime)location.LocationRuntime).SerializedQuery;
					}
					if (!base.DesignMode)
					{
						string key = PrefixPartSpecificID("crScripts");
						if (!Page.ClientScript.IsClientScriptBlockRegistered(key))
						{
							StringBuilder stringBuilder = new StringBuilder(1024);
							stringBuilder.Append("<script language=\"JavaScript\" >");
							stringBuilder.Append("function ");
							stringBuilder.Append(strCreateAlertMeFunc);
							stringBuilder.Append("() {var F=document.forms[0]; ");
							stringBuilder.Append("var PQ=document.getElementsByName('P_Query'); ");
							stringBuilder.Append("var PL=document.getElementsByName('P_LastNotificationTime'); ");
							stringBuilder.Append("PQ[0].value='");
							stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode));
							stringBuilder.Append("'; PL[0].value='");
							stringBuilder.Append(DateTime.Now.ToString(CultureInfo.InvariantCulture));
							stringBuilder.Append("'; F.method='POST'; F.action='");
							stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.SiteUrl);
							stringBuilder.Append("_layouts/SubNew.aspx?ATName=");
							stringBuilder.Append(Microsoft.Office.Server.Search.Query.SearchAlertHandler._searchTemplateName);
							stringBuilder.Append("&Title=");
							stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.HtmlUrlAttributeEncode(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_AESearchAlertTitle) + text))));
							stringBuilder.Append("&Source=");
							Uri uri = new Uri(SPAlternateUrl.ContextUri, Page.Request.RawUrl);
							stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.HtmlUrlAttributeEncode(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(uri.ToString()))));
							stringBuilder.Append("'; F.__VIEWSTATE.name='NOVIEWSTATE'; F.submit(); if(F.NOVIEWSTATE!=null){F.NOVIEWSTATE.name='__VIEWSTATE';}; }");
							stringBuilder.Append("</script>");
							Page.ClientScript.RegisterClientScriptBlock(GetType(), key, stringBuilder.ToString());
						}
					}
				}
				CssRegistration.Register("Themable/search.css");
				base.OnPreRender(e);
				if (qdra != null)
				{
					qdra.TraceLog.Report(this, WebpartTypeName + "::OnPreRender", DateTime.Now - now);
				}
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcNoKeywordException)
			{
				xmlResponseDoc = new XmlDocument();
				XmlElement newChild = xmlResponseDoc.CreateElement("All_Results");
				xmlResponseDoc.AppendChild(newChild);
				bIsNoKeywordException = true;
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex2)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, base.ShowMessages));
				bIsSrhdcError = true;
				errorId = ex2.ErrorCode;
				if (ex2.InnerException != null)
				{
					_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex2.ToString());
				}
			}
			catch (Exception ex3)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex3, base.ShowMessages));
			}
		}
	}

	internal override string GetQueryLoggingRegularExpression()
	{
		string text = QueryInfo.NormalizeWebPartIdForScript(base.WebpartId);
		return "/^(SRB_" + text + "_|BBR_|SRSUM_DYM_)/";
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		string name = Title + " RenderWebPart";
		using (new SPMonitoredScope(name))
		{
			try
			{
				DateTime now = DateTime.Now;
				if (SPContext.Current != null && SPContext.Current.IsDesignTime)
				{
					writer.Write(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ActionLinks_StaticString_Text));
					return;
				}
				if (bForceOnInit && !_QueryError.HasError)
				{
					writer.Write("<span class=ms-descriptiontext>" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_RefreshPageToSeeChanges_Text)) + "</span>");
					return;
				}
				if (!ShowSearchResults && ShowActionLinks)
				{
					writer.Write("<div id=\"SAL\" class=\"srch-WPBody\" >");
				}
				else
				{
					writer.Write("<div id=\"CSR\" class=\"srch-WPBody\" >");
				}
				if (_QueryError.HasError && _QueryError.IsFatal && ShowSearchResults)
				{
					base.ShowMessages = true;
				}
				base.RenderWebPart(writer);
				writer.Write("</div>");
				if (qdra != null)
				{
					qdra.TraceLog.Report(this, WebpartTypeName + "::Render", DateTime.Now - now);
				}
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, base.ShowMessages));
				bIsSrhdcError = true;
				errorId = ex.ErrorCode;
				if (ex.InnerException != null)
				{
					_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
				}
			}
			catch (Exception ex2)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, base.ShowMessages));
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override void CreateChildControls()
	{
		string name = Title + " CreateChildControls";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			try
			{
				base.CreateChildControls();
			}
			catch (Exception ex)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, base.ShowMessages));
			}
			ThrowIfInternalException();
			if (qdra != null)
			{
				qdra.TraceLog.Report(this, WebpartTypeName + "::CreateChildControls", DateTime.Now - now);
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override bool ConnectToDataSourceControl()
	{
		return false;
	}

	private SortXsltList CreateSortXml()
	{
		Microsoft.Office.Server.Search.Query.FullResultLocationList fullResultLocationList = null;
		foreach (LocationList item in qdra)
		{
			if (item is Microsoft.Office.Server.Search.Query.FullResultLocationList)
			{
				fullResultLocationList = (Microsoft.Office.Server.Search.Query.FullResultLocationList)item;
				if (fullResultLocationList != null && fullResultLocationList.Count == 1)
				{
					break;
				}
			}
		}
		SortXsltList sortXsltList = new SortXsltList();
		if (fullResultLocationList != null && fullResultLocationList[0] != null && fullResultLocationList[0].Config.Type == LocationType.FASTSearch)
		{
			if (resultSorting == null)
			{
				resultSorting = ResultSorting.GetResultSorting(SortXml);
			}
			string currentSort = "";
			bool ascendingSort = true;
			FillSorting(queryReader, ref currentSort, ref ascendingSort, resultSorting);
			string rawUrl = Page.Request.RawUrl;
			Microsoft.Office.Server.Search.WebControls.IUrlBuilder urlBuilder = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.CreateUrlBuilder(rawUrl.Split(split)[0]);
			urlBuilder.CopyAllParams();
			urlBuilder.RemoveParam(Microsoft.Office.Server.Search.WebControls.SearchWPCommon.m_csQIViewArr[(int)_qryID]);
			urlBuilder.RemoveParam(Microsoft.Office.Server.Search.WebControls.SearchWPCommon.m_csQIStartAtArr[(int)_qryID]);
			if (_qryID == QueryId.Query1)
			{
				urlBuilder.RemoveParam("v");
				urlBuilder.RemoveParam("start");
			}
			if (resultSorting != null)
			{
				foreach (SortableField sortableField in resultSorting.SortableFields)
				{
					bool flag = false;
					if (sortableField.Display)
					{
						if (currentSort.Equals(sortableField.FieldID))
						{
							flag = true;
						}
						if (sortableField.SupportsSortDirection)
						{
							urlBuilder.SetParam(Microsoft.Office.Server.Search.WebControls.SearchWPCommon.m_csQIViewArr[(int)_qryID], sortableField.GetFSSortProperty(ascending: true));
							string uRL = urlBuilder.URL;
							sortXsltList.SortList.Add(new SortXsltEntry
							{
								DisplayName = sortableField.GetLocalizedDisplayAscDesc(ascending: true),
								SelectionUrl = uRL,
								SortId = sortableField.FieldID,
								IsSelected = (flag && sortableField.IsAscendingSort(ascendingSort))
							});
							urlBuilder.SetParam(Microsoft.Office.Server.Search.WebControls.SearchWPCommon.m_csQIViewArr[(int)_qryID], sortableField.GetFSSortProperty(ascending: false));
							uRL = urlBuilder.URL;
							sortXsltList.SortList.Add(new SortXsltEntry
							{
								DisplayName = sortableField.GetLocalizedDisplayAscDesc(ascending: false),
								SelectionUrl = uRL,
								SortId = sortableField.FieldID,
								IsSelected = (flag && sortableField.IsAscendingSort(!ascendingSort))
							});
						}
						else
						{
							urlBuilder.SetParam(Microsoft.Office.Server.Search.WebControls.SearchWPCommon.m_csQIViewArr[(int)_qryID], sortableField.FieldID);
							string uRL2 = urlBuilder.URL;
							sortXsltList.SortList.Add(new SortXsltEntry
							{
								DisplayName = sortableField.DisplayText,
								SelectionUrl = uRL2,
								SortId = sortableField.FieldID,
								IsSelected = flag
							});
						}
					}
				}
			}
		}
		return sortXsltList;
	}

	private static void FillSorting(Microsoft.Office.Server.Search.WebControls.KeywordQueryReader queryReader, ref string currentSort, ref bool ascendingSort, ResultSorting resultSorting)
	{
		ascendingSort = true;
		currentSort = queryReader.DefaultSort;
		if (!string.IsNullOrEmpty(currentSort))
		{
			if (currentSort.StartsWith("+"))
			{
				currentSort = currentSort.Substring(1);
			}
			else if (currentSort.StartsWith("-"))
			{
				ascendingSort = false;
				currentSort = currentSort.Substring(1);
			}
			if (!resultSorting.ContainsFieldID(currentSort))
			{
				currentSort = GetDefaultExtendedSorting(resultSorting, currentSort, out ascendingSort);
			}
		}
		else
		{
			currentSort = GetDefaultExtendedSorting(resultSorting, currentSort, out ascendingSort);
		}
	}

	private static string GetDefaultExtendedSorting(ResultSorting resSort, string currentSort, out bool ascendingSort)
	{
		ascendingSort = true;
		if (resSort != null)
		{
			SortableField sortableField = resSort.DefaultSortField();
			if (sortableField != null)
			{
				currentSort = sortableField.FieldID;
				ascendingSort = sortableField.DefaultSortDirection == SortDirection.Ascending;
			}
			else if (resSort.SortableFields != null)
			{
				foreach (SortableField sortableField2 in resSort.SortableFields)
				{
					if (sortableField2.Display)
					{
						currentSort = sortableField2.FieldID;
						ascendingSort = sortableField2.DefaultSortDirection == SortDirection.Ascending;
						return currentSort;
					}
				}
			}
		}
		return currentSort;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override void ModifyXsltArgumentList(ArgumentClassWrapper argList)
	{
		try
		{
			base.ModifyXsltArgumentList(argList);
			ModifyXsltArgumentListInternal(argList);
		}
		catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, base.ShowMessages));
			bIsSrhdcError = true;
			errorId = ex.ErrorCode;
			if (ex.InnerException != null)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
			}
		}
		catch (Exception ex2)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, base.ShowMessages));
		}
	}

	private void ModifyXsltArgumentListInternal(ArgumentClassWrapper argList)
	{
		Microsoft.Office.Server.Search.Query.FullResultLocationList fullResultLocationList = null;
		foreach (LocationList item in qdra)
		{
			if (item is Microsoft.Office.Server.Search.Query.FullResultLocationList)
			{
				fullResultLocationList = (Microsoft.Office.Server.Search.Query.FullResultLocationList)item;
				if (fullResultLocationList != null && fullResultLocationList.Count == 1)
				{
					break;
				}
			}
		}
		if (_showActionLinks && (fullResultLocationList == null || (fullResultLocationList[0].Config.Type != LocationType.LocalSharepoint && LocationType.FASTSearch != fullResultLocationList[0].Config.Type)))
		{
			argList.SetParameter("ShowActionLinks", string.Empty, false);
			return;
		}
		string rawUrl = Page.Request.RawUrl;
		if (bIsNoKeywordException)
		{
			if (!_showActionLinks && _ShowSearchResults)
			{
				argList.SetParameter("IsNoKeyword", string.Empty, bIsNoKeywordException);
			}
			argList.SetParameter("ShowActionLinks", string.Empty, false);
			if (_qryID != QueryId.Query1)
			{
				argList.SetParameter("IsFixedQuery", string.Empty, true);
			}
			return;
		}
		argList.SetParameter("ShowActionLinks", string.Empty, _showActionLinks);
		if (ShowActionLinks || (fullResultLocationList != null && !NoResults()))
		{
			argList.SetParameter("ShowMessage", string.Empty, false);
		}
		else
		{
			argList.SetParameter("ShowMessage", string.Empty, true);
		}
		Microsoft.Office.Server.Search.WebControls.IUrlBuilder urlBuilder = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.CreateUrlBuilder(rawUrl.Split(split)[0]);
		if (DateView || RelevanceView)
		{
			urlBuilder.CopyAllParams();
			urlBuilder.RemoveParam(Microsoft.Office.Server.Search.WebControls.SearchWPCommon.m_csQIViewArr[(int)_qryID]);
			urlBuilder.RemoveParam(Microsoft.Office.Server.Search.WebControls.SearchWPCommon.m_csQIStartAtArr[(int)_qryID]);
			if (_qryID == QueryId.Query1)
			{
				urlBuilder.RemoveParam("v");
				urlBuilder.RemoveParam("start");
			}
		}
		if (fullResultLocationList != null && fullResultLocationList[0] != null && fullResultLocationList[0].Config.Type != LocationType.FASTSearch)
		{
			ResultsView resultsView = ResultsView.Relevance;
			if (!string.IsNullOrEmpty(queryReader.DefaultSort))
			{
				if (string.Compare(queryReader.DefaultSort, "date", StringComparison.OrdinalIgnoreCase) == 0)
				{
					resultsView = ResultsView.Modified_Date;
				}
			}
			else
			{
				resultsView = DefaultSort;
			}
			string value = string.Empty;
			switch (resultsView)
			{
			case ResultsView.Relevance:
				value = "0";
				argList.SetParameter("ResultsBy", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRResultsBy) + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRRelevance));
				if (DateView || DefaultSort == ResultsView.Modified_Date)
				{
					urlBuilder.SetParam(Microsoft.Office.Server.Search.WebControls.SearchWPCommon.m_csQIViewArr[(int)_qryID], "date");
					string uRL2 = urlBuilder.URL;
					argList.SetParameter("ViewByUrl", string.Empty, uRL2);
					argList.SetParameter("ViewByValue", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRViewBy) + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRDate));
				}
				break;
			case ResultsView.Modified_Date:
				value = "1";
				argList.SetParameter("ResultsBy", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRResultsBy) + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRDate));
				if (RelevanceView || DefaultSort == ResultsView.Relevance)
				{
					urlBuilder.SetParam(Microsoft.Office.Server.Search.WebControls.SearchWPCommon.m_csQIViewArr[(int)_qryID], "relevance");
					string uRL = urlBuilder.URL;
					argList.SetParameter("ViewByUrl", string.Empty, uRL);
					argList.SetParameter("ViewByValue", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRViewBy) + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRRelevance));
				}
				break;
			}
			if (RelevanceView || DateView)
			{
				argList.SetParameter("ShowDropDown", string.Empty, "true");
			}
			else
			{
				argList.SetParameter("ShowDropDown", string.Empty, "false");
			}
			argList.SetParameter("DropDownOption", string.Empty, value);
			argList.SetParameter("Relevancy", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRRelevance));
			argList.SetParameter("ModifiedDate", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_ModifiedDate));
			argList.SetParameter("SortOptions", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_SortOptions));
		}
		argList.SetParameter("SortBy", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_SortBy));
		argList.SetParameter("PictureTaken", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PictureTaken));
		argList.SetParameter("Multiply", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_Multiply));
		if (MoreResultsLink != null && _qryID != QueryId.Query1 && !string.IsNullOrEmpty(base.FixedQuery))
		{
			if (string.IsNullOrEmpty(MoreResultsText))
			{
				MoreResultsText = "More results ...";
			}
			argList.SetParameter("MoreResultsText", string.Empty, MoreResultsText);
			argList.SetParameter("MoreResultsLink", string.Empty, MoreResultsLink);
		}
		if (base.RemoveDuplicates)
		{
			argList.SetParameter("CollapseDuplicatesText", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRViewDuplicates));
			Microsoft.Office.Server.Search.WebControls.IUrlBuilder urlBuilder2 = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.CreateUrlBuilder(rawUrl.Split(split)[0]);
			urlBuilder2.CopyAllParams();
			urlBuilder2.RemoveParam(Microsoft.Office.Server.Search.WebControls.SearchWPCommon.m_csQIStartAtArr[(int)_qryID]);
			if (_qryID == QueryId.Query1)
			{
				urlBuilder2.RemoveParam("start");
			}
			urlBuilder2.RemoveParam("k");
			string param = urlBuilder2.GetParam("k");
			if (!string.IsNullOrEmpty(param))
			{
				urlBuilder2.SetParam("k", string.Empty);
				string value2 = urlBuilder2.URL + "$$COLLAPSE_PARAM$$%20";
				argList.SetParameter("CollapsingStatusLink", string.Empty, value2);
			}
		}
		string value3 = queryReader.Keywords;
		if (string.IsNullOrEmpty(value3))
		{
			value3 = string.Empty;
		}
		argList.SetParameter("Keyword", string.Empty, value3);
		argList.SetParameter("DisplayDiscoveredDefinition", string.Empty, _displayDiscoveredDefinition);
		if (fullResultLocationList != null && fullResultLocationList[0] != null && fullResultLocationList[0].Config.Type != LocationType.FASTSearch && _DisplayAlertMeLink && _showActionLinks)
		{
			argList.SetParameter("AlertMeText", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_QSAlerts_Text));
			string value4 = "javascript:" + strCreateAlertMeFunc + "();";
			argList.SetParameter("AlertMeLink", string.Empty, value4);
		}
		SPContext current2 = SPContext.Current;
		if (current2 == null)
		{
			throw new ArgumentNullException("SPContext.Current");
		}
		SPWeb web = current2.Web;
		if (web == null)
		{
			throw new ArgumentNullException("SPContext.Current.Web");
		}
		StringBuilder stringBuilder = new StringBuilder();
		if (web.AllowRssFeeds && _DisplayRSSLink && _showActionLinks)
		{
			string locResourceString = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_QSRSS_Text);
			argList.SetParameter("SrchRSSText", string.Empty, locResourceString);
			string text = queryReader.GetSearchedQueryString();
			if (!string.IsNullOrEmpty(text) && fullResultLocationList != null && fullResultLocationList.Count > 0 && !string.IsNullOrEmpty(fullResultLocationList[0].SupplementaryQueries))
			{
				text = text + "&a=" + fullResultLocationList[0].SupplementaryQueries;
			}
			string serverRelativeUrl = web.ServerRelativeUrl;
			string url = web.Url;
			string empty = string.Empty;
			empty = (string.IsNullOrEmpty(serverRelativeUrl) ? "/_layouts/srchrss.aspx" : ((!serverRelativeUrl.EndsWith("/", StringComparison.OrdinalIgnoreCase)) ? (serverRelativeUrl + "/_layouts/srchrss.aspx") : (serverRelativeUrl + "_layouts/srchrss.aspx")));
			Uri uri = new Uri(SPAlternateUrl.ContextUri, Page.Request.RawUrl);
			string originalString = uri.OriginalString;
			stringBuilder.Append(url);
			stringBuilder.Append("/_layouts/srchrss.aspx");
			if (text.Length > 0)
			{
				if (fullResultLocationList != null && fullResultLocationList[0].EnablePhonetic)
				{
					text += "&ep=1";
				}
				if (fullResultLocationList != null && fullResultLocationList[0].EnableNicknames)
				{
					text += "&en=1";
				}
				if (fullResultLocationList != null && fullResultLocationList[0].EnableStemming)
				{
					text += "&es=1";
				}
				empty = empty + text + "&source=" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(originalString);
				stringBuilder.Append(text);
			}
			else
			{
				empty = empty + "?source=" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(originalString);
				stringBuilder.Append(text);
			}
			if (fullResultLocationList != null && fullResultLocationList[0] != null && fullResultLocationList[0].Config.Type == LocationType.FASTSearch)
			{
				empty = empty + "&provider=" + LocationType.FASTSearch.ToString("G");
				stringBuilder.Append("&provider=" + LocationType.FASTSearch.ToString("G"));
			}
			argList.SetParameter("SrchRSSLink", string.Empty, empty);
			string key = "SearchRssLinkScriptKey_" + ClientID;
			if (!Page.ClientScript.IsStartupScriptRegistered(GetType(), key))
			{
				new StringBuilder();
				string script = string.Format(CultureInfo.CurrentUICulture, "\r\n<script type='text/javascript'>\r\n<!--\r\nvar headers = document.getElementsByTagName('head');\r\nif (headers != null && headers.length > 0) {{\r\n    var headElmt = headers[0];\r\n    if (headElmt != null) {{\r\n        var linkNode = document.createElement('link');\r\n        linkNode.type = 'application/rss+xml';\r\n        linkNode.rel = 'alternate';\r\n        linkNode.title = '{0}';\r\n        linkNode.href = '{1}';\r\n        headElmt.appendChild(linkNode);\r\n    }}\r\n}}\r\n// -->\r\n</script>\r\n", new object[2]
				{
					SPHttpUtility.EcmaScriptStringLiteralEncode(locResourceString),
					SPHttpUtility.EcmaScriptStringLiteralEncode(empty)
				});
				Page.ClientScript.RegisterStartupScript(GetType(), key, script);
			}
		}
		string text2 = string.Empty;
		if (HttpContext.Current != null)
		{
			text2 = HttpContext.Current.Request.UserAgent;
		}
		if (_showActionLinks)
		{
			string locResourceString2 = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_QSSP_Text);
			argList.SetParameter("SearchProviderText", string.Empty, locResourceString2);
			string locResourceString3 = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_QSSPALT_Text);
			argList.SetParameter("SearchProviderAlt", string.Empty, locResourceString3);
			string serverRelativeUrl2 = web.ServerRelativeUrl;
			StringBuilder stringBuilder2 = new StringBuilder();
			if (string.IsNullOrEmpty(serverRelativeUrl2))
			{
				stringBuilder2.Append('/');
				stringBuilder2.Append("_layouts/srchconnectorgenerator.aspx");
			}
			else
			{
				stringBuilder2.Append(StringUtils.ConcatUrls(serverRelativeUrl2, "_layouts/srchconnectorgenerator.aspx"));
			}
			Uri uri2 = new Uri(SPAlternateUrl.ContextUri, Page.Request.RawUrl);
			string originalString2 = uri2.OriginalString;
			stringBuilder2.Append("?resultslink=");
			stringBuilder2.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(TrimKeyword(originalString2)));
			if (stringBuilder.Length > 0)
			{
				stringBuilder2.Append("&rsslink=");
				stringBuilder2.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(TrimKeyword(stringBuilder.ToString())));
			}
			string empty2 = string.Empty;
			try
			{
				empty2 = fullResultLocationList[0].Config.InternalName;
			}
			catch (Exception)
			{
				ULS.SendTraceTag(1684942905u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "FullLocationList is not available");
				throw;
			}
			if (!string.IsNullOrEmpty(empty2))
			{
				stringBuilder2.Append("&locationname=");
				stringBuilder2.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(empty2));
			}
			if (fullResultLocationList != null && fullResultLocationList[0] != null && fullResultLocationList[0].Config.Type == LocationType.FASTSearch)
			{
				stringBuilder2.Append("&provider=" + LocationType.FASTSearch.ToString("G"));
			}
			if (ShowWindowsSearch && !string.IsNullOrEmpty(empty2) && !string.IsNullOrEmpty(text2) && text2.IndexOf("Windows NT 6.1", StringComparison.OrdinalIgnoreCase) > -1)
			{
				argList.SetParameter("SearchProviderLink", string.Empty, stringBuilder2.ToString());
			}
			HtmlHead header = Page.Header;
			if (header != null && !string.IsNullOrEmpty(ID))
			{
				stringBuilder2.Append("&s=0");
				string script2 = string.Format(CultureInfo.CurrentUICulture, "\r\n<script type='text/javascript'>\r\n<!--\r\ndocument.write('<link rel=\"search\" type=\"application/opensearchdescription+xml\" title=\"{0}\" href=\"{1}\" />');\r\n// -->\r\n</script>\r\n", new object[2]
				{
					HttpEncodingUtility.HtmlAttributeEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_WindowsSearchFromIE)),
					HttpEncodingUtility.HtmlAttributeEncode(stringBuilder2.ToString())
				});
				string key2 = "SearchConnectorProviderKey_" + ID;
				if (!Page.ClientScript.IsStartupScriptRegistered(GetType(), key2))
				{
					Page.ClientScript.RegisterStartupScript(GetType(), key2, script2);
				}
			}
		}
		string locResourceString4 = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_ThisList_Label);
		if (string.IsNullOrEmpty(queryReader.Scope) || !queryReader.Scope.Equals(locResourceString4, StringComparison.CurrentCultureIgnoreCase))
		{
			argList.SetParameter("IsThisListScope", string.Empty, false);
		}
		else
		{
			argList.SetParameter("IsThisListScope", string.Empty, true);
		}
		if (fullResultLocationList != null && fullResultLocationList[0] != null && fullResultLocationList[0].Config.Type == LocationType.FASTSearch)
		{
			argList.SetParameter("EnableSimilarFind", string.Empty, EnableSimilarFind);
			string rawUrl2 = Page.Request.RawUrl;
			Microsoft.Office.Server.Search.WebControls.IUrlBuilder urlBuilder3 = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.CreateUrlBuilder(rawUrl2.Split(split)[0]);
			urlBuilder3.CopyAllParams();
			urlBuilder3.RemoveParam("similarto");
			urlBuilder3.RemoveParam("rpf_sortsimilar:enabled");
			urlBuilder3.RemoveParam("similartype");
			urlBuilder3.RemoveParam("start1");
			argList.SetParameter("SimilarFindBaseURL", string.Empty, urlBuilder3.URL);
			StringBuilder stringBuilder3 = new StringBuilder("&Source=");
			stringBuilder3.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(SPAlternateUrl.ContextUri.AbsoluteUri));
			argList.SetParameter("ViewInBrowserReturnUrl", string.Empty, stringBuilder3.ToString());
			argList.SetParameter("EnableDocumentPreviewPowerPoint", string.Empty, EnableDocumentPreviewPowerPoint);
			argList.SetParameter("EnableDocumentPreviewWord", string.Empty, EnableDocumentPreviewWord);
			argList.SetParameter("PreviewWindowSize", string.Empty, PreviewWindowSize);
			argList.SetParameter("ThumbnailTooltip", string.Empty, SPEncode.ScriptEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FS_ThumbnailTooltip)));
			argList.SetParameter("ThumbnailTooltipLoading", string.Empty, SPEncode.ScriptEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FS_ThumbnailTooltipLoading)));
			argList.SetParameter("ThumbnailTooltipEmptyPres", string.Empty, SPEncode.ScriptEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FS_ThumbnailTooltipEmptyPres)));
			argList.SetParameter("ThumbnailTooltipLoadingFailed", string.Empty, SPEncode.ScriptEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FS_ThumbnailTooltipLoadingFailed)));
			argList.SetParameter("OpenPreviewLink", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FS_OpenPreviewLink));
			argList.SetParameter("ClosePreviewLink", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FS_ClosePreviewLink));
			argList.SetParameter("TotalDocumentPreview", string.Empty, TotalNumberDocumentPreview);
			argList.SetParameter("ConcurrentDocumentPreview", string.Empty, ConcurrentNumberDocumentPreview);
			SPContext context = SPContext.GetContext(HttpContext.Current);
			if (context != null && context.Site != null)
			{
				argList.SetParameter("AAMZone", string.Empty, string.Concat((int)context.Site.Zone));
			}
			else
			{
				argList.SetParameter("AAMZone", string.Empty, string.Concat(0));
			}
			argList.SetParameter("FindSimilarLinkText", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FS_FindSimilarLinkText));
			argList.SetParameter("DuplicatesLinkText", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.CoreResultsToolPart_FS_DuplicatesLinkText));
		}
		if (ShowLangPicker)
		{
			UserPreference userPreference = UserPreference.GetUserPreference();
			if (userPreference != null && userPreference.QueryLanguages != null && userPreference.QueryLanguages.Length > 1)
			{
				argList.SetParameter("LangPickerHeading", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_LanguagePicker_Heading));
				StringBuilder stringBuilder4 = new StringBuilder();
				Microsoft.Office.Server.Search.WebControls.IUrlBuilder urlBuilder4 = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.CreateUrlBuilder(rawUrl.Split(split)[0]);
				urlBuilder4.CopyAllParams();
				urlBuilder4.RemoveParam(Microsoft.Office.Server.Search.WebControls.SearchCommon.QIQueryLanguageIDArr[(int)_qryID]);
				int[] queryLanguages = userPreference.QueryLanguages;
				for (int i = 0; i < queryLanguages.Length; i++)
				{
					int num = queryLanguages[i];
					urlBuilder4.SetParam(Microsoft.Office.Server.Search.WebControls.SearchCommon.QIQueryLanguageIDArr[(int)_qryID], num.ToString(CultureInfo.InvariantCulture));
					AppendLangPickerItemXml(stringBuilder4, num, urlBuilder4.URL, queryReader.QueryLanguageID == num);
				}
				XmlDocument xmlDocument = new XmlDocument();
				XmlDocumentFragment xmlDocumentFragment = xmlDocument.CreateDocumentFragment();
				xmlDocumentFragment.InnerXml = stringBuilder4.ToString();
				argList.SetParameter("LangPickerNodeSet", string.Empty, xmlDocumentFragment.CreateNavigator().Select("language"));
			}
		}
		argList.SetParameter("NoFixedQuery", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRNoFixedQuery));
		argList.SetParameter("NoKeyword", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRNoKeyword));
		argList.SetParameter("NoResults", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRNoResults));
		argList.SetParameter("NoResults1", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRNoResults1));
		argList.SetParameter("NoResults2", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRNoResults2));
		argList.SetParameter("NoResults3", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRNoResults3));
		argList.SetParameter("NoResults4", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRNoResults4));
		argList.SetParameter("ResultsNotFound", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_ResultsNotFound));
		argList.SetParameter("NoResultsSuggestion", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_NoResultsSuggestion));
		argList.SetParameter("NoResultsSuggestion1", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_NoResultsSuggestion1));
		argList.SetParameter("NoResultsSuggestion2", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_NoResultsSuggestion2));
		argList.SetParameter("NoResultsSuggestion3", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_NoResultsSuggestion3));
		argList.SetParameter("NoResultsSuggestion4", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_NoResultsSuggestion4));
		if (web.WebTemplate.Equals("SRCHCEN", StringComparison.OrdinalIgnoreCase))
		{
			argList.SetParameter("NoResultsSuggestion5", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_NoResultsSuggestion5));
		}
		if (SearchHelper.IsSearchSKU)
		{
			argList.SetParameter("IsSearchServer", string.Empty, "1");
		}
		argList.SetParameter("AdditionalResources", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_AdditionalResources));
		argList.SetParameter("AdditionalResources1", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_AdditionalResources1));
		argList.SetParameter("AdditionalResources2", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_AdditionalResources2));
		argList.SetParameter("Period", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_Period));
		argList.SetParameter("SearchHelp", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_SearchHelp));
		argList.SetParameter("DefinitionIntro", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_CRDefinition_Intro));
		argList.SetParameter("Tags", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_Tags));
		argList.SetParameter("Authors", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_Authors));
		argList.SetParameter("Date", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_Date));
		argList.SetParameter("Size", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_Size));
		argList.SetParameter("ViewInBrowser", string.Empty, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_ViewInBrowser));
	}

	private static string TrimKeyword(string inputUrl)
	{
		string[] array = inputUrl.Split(new char[1] { '?' }, 2);
		if (array.Length == 2 && !string.IsNullOrEmpty(array[1]))
		{
			string[] array2 = array[1].Split('&');
			string[] array3 = array2;
			foreach (string text in array3)
			{
				if (text.StartsWith("k=", StringComparison.OrdinalIgnoreCase))
				{
					string text2 = text + '&';
					if (array[1].Contains(text2))
					{
						return array[0] + '?' + array[1].Replace(text2, "");
					}
					if (array[1].Contains(text))
					{
						return array[0] + '?' + array[1].Replace(text, "");
					}
				}
			}
		}
		return inputUrl;
	}

	internal string PrefixPartSpecificID(string str)
	{
		return strUniqueNamePrefix + str;
	}

	private bool NoResults()
	{
		if (qdra == null)
		{
			return true;
		}
		foreach (LocationList item in qdra)
		{
			if (item != null && item.ReturnedResults > 0)
			{
				return false;
			}
		}
		return true;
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

	private void ThrowIfInternalException()
	{
		if (internalException != null)
		{
			throw new WebPartPageUserException(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_SearchInternalError_Text), internalException);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override XPathNavigator GetXPathNavigator(string viewPath)
	{
		string name = Title + " GetXPathNavigator";
		using (new SPMonitoredScope(name))
		{
			if (bIsSrhdcError || _QueryError.HasError)
			{
				return null;
			}
			try
			{
				if (!ShowSearchResults)
				{
					xmlResponseDoc = new XmlDocument();
					XmlElement xmlElement = xmlResponseDoc.CreateElement("All_Results");
					SortXsltList sortXsltList = CreateSortXml();
					if (sortXsltList != null && sortXsltList.SortList != null && sortXsltList.SortList.Count > 0)
					{
						XmlElement asXmlNode = sortXsltList.GetAsXmlNode(xmlResponseDoc);
						if (asXmlNode != null)
						{
							xmlElement.AppendChild(asXmlNode);
						}
					}
					xmlResponseDoc.AppendChild(xmlElement);
					return xmlResponseDoc.CreateNavigator();
				}
				EnsureWebpartReady();
				CoreResultsDatasource coreResultsDatasource = DataSource as CoreResultsDatasource;
				CoreResultsDatasourceView coreResultsDatasourceView = coreResultsDatasource.GetView() as CoreResultsDatasourceView;
				xmlResponseDoc = coreResultsDatasourceView.GetXmlResponseDoc(null);
				XPathNavigator result = ((xmlResponseDoc == null) ? null : xmlResponseDoc.CreateNavigator());
				base.ShouldRender = true;
				return result;
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcNoKeywordException)
			{
				xmlResponseDoc = new XmlDocument();
				XmlElement newChild = xmlResponseDoc.CreateElement("All_Results");
				xmlResponseDoc.AppendChild(newChild);
				bIsNoKeywordException = true;
				return xmlResponseDoc.CreateNavigator();
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex2)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, base.ShowMessages));
				bIsSrhdcError = true;
				errorId = ex2.ErrorCode;
				if (ex2.InnerException != null)
				{
					_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex2.ToString());
				}
				return null;
			}
			catch (Exception ex3)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex3, base.ShowMessages));
				return null;
			}
		}
	}

	internal override void SetQueryLoggingValues()
	{
		base.SetQueryLoggingValues();
		if (!(DataSource is SearchResultsBaseDatasource searchResultsBaseDatasource))
		{
			ULS.SendTraceTag(1702442873u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Data source is null.");
			throw new WebPartPageUserException(_DataSourceIsNullError);
		}
		SearchResultsBaseDatasourceView searchResultsBaseDatasourceView = searchResultsBaseDatasource.GetView();
		if (searchResultsBaseDatasourceView.LocationList == null || searchResultsBaseDatasourceView.LocationList.Count != 1 || searchResultsBaseDatasourceView.LocationList[0].Config.Type == LocationType.OpenSearch)
		{
			return;
		}
		try
		{
			searchResultsBaseDatasourceView.LocationList[0].QueryInfo.ResultView = (short)(ResultsView)Enum.Parse(typeof(ResultsView), queryReader.DefaultSort, ignoreCase: true);
		}
		catch (ArgumentException)
		{
			searchResultsBaseDatasourceView.LocationList[0].QueryInfo.ResultView = 0;
		}
	}

	protected override void SetVisualization()
	{
		if (!base.UseLocationVisualization || string.IsNullOrEmpty(EffectiveLocation))
		{
			return;
		}
		LocationConfigurationCollection locationConfigurations = Microsoft.Office.Server.Search.Administration.LocationCacheManager.GetLocationCache((SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current), forceRefresh: false).LocationConfigurations;
		LocationConfiguration configuration = null;
		locationConfigurations.TryGetLocationConfigurationByInternalName(EffectiveLocation, out configuration);
		if (configuration == null)
		{
			ULS.SendTraceTag(1684942945u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "CoreResultsWebpart: Couldnt find location with internal name {0}", EffectiveLocation);
			return;
		}
		if (configuration.FullVisualization == null)
		{
			ULS.SendTraceTag(1684942946u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "CoreResultsWebpart: Couldnt find full visualisation for location: {0}", EffectiveLocation);
			return;
		}
		if (!string.Equals(Xsl, configuration.FullVisualization.Xsl, StringComparison.Ordinal))
		{
			string name = Title + " SetVisualization";
			using (new SPMonitoredScope(name))
			{
				Xsl = configuration.FullVisualization.Xsl;
			}
		}
		base.PropertiesToRetrieve = configuration.FullVisualization.Properties;
		if (ShowSearchResults)
		{
			base.SampleData = configuration.FullVisualization.SampleData;
		}
		else
		{
			base.SampleData = "<All_Results></All_Results>";
		}
	}

	protected override void CreateDataSource()
	{
		DataSource = new CoreResultsDatasource(this);
	}

	protected override void ConfigureDataSourceProperties()
	{
		if (!ShowSearchResults)
		{
			return;
		}
		base.ConfigureDataSourceProperties();
		if (!(DataSource is CoreResultsDatasource coreResultsDatasource))
		{
			throw new WebPartPageUserException(_DataSourceIsNullError);
		}
		coreResultsDatasource.Location = EffectiveLocation;
		coreResultsDatasource.ResultsPerPage = ((base.ResultsPerPage >= 1 && base.ResultsPerPage <= 50) ? base.ResultsPerPage : 10);
		coreResultsDatasource.SupplementalQuery = coreResultsDatasource.SupplementalQuery + " " + queryReader.AppendedQuery;
		LocationConfigurationCollection locationConfigurations = Microsoft.Office.Server.Search.Administration.LocationCacheManager.GetLocationCache((SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current), forceRefresh: false).LocationConfigurations;
		LocationConfiguration configuration = null;
		locationConfigurations.TryGetLocationConfigurationByInternalName(EffectiveLocation, out configuration);
		if (configuration != null && configuration.Type == LocationType.FASTSearch)
		{
			string defaultFASTSearchSort = qdra.DefaultFASTSearchSort;
			if (!string.IsNullOrEmpty(defaultFASTSearchSort))
			{
				defaultFASTSearchSort = SPHttpUtility.UrlKeyValueEncode(defaultFASTSearchSort);
				if (defaultFASTSearchSort.StartsWith("%2d", StringComparison.OrdinalIgnoreCase))
				{
					coreResultsDatasource.SortOrder.Add(defaultFASTSearchSort.Substring(3), SortDirection.Descending);
				}
				else if (defaultFASTSearchSort.StartsWith("%2b", StringComparison.OrdinalIgnoreCase))
				{
					coreResultsDatasource.SortOrder.Add(defaultFASTSearchSort.Substring(3), SortDirection.Ascending);
				}
				else
				{
					coreResultsDatasource.SortOrder.Add(defaultFASTSearchSort, SortDirection.Ascending);
				}
			}
		}
		else if (!string.IsNullOrEmpty(queryReader.DefaultSort))
		{
			if (string.Compare(queryReader.DefaultSort, "date", ignoreCase: false, CultureInfo.InvariantCulture) == 0)
			{
				coreResultsDatasource.SortOrder.Add("Write", SortDirection.Descending);
			}
		}
		else if (ResultsView.Modified_Date == ((CoreResultsWebPart)coreResultsDatasource.ParentWebpart).DefaultSort)
		{
			coreResultsDatasource.SortOrder.Add("Write", SortDirection.Descending);
		}
		if (!string.IsNullOrEmpty(queryReader.RankingModelID))
		{
			coreResultsDatasource.RankingModelID = queryReader.RankingModelID;
		}
		if (!base.UseLocationVisualization)
		{
			coreResultsDatasource.PropertiesToRetrieve = base.PropertiesToRetrieve;
		}
	}

	protected override bool RequiresWebPartClientScript()
	{
		return false;
	}

	private static void AppendLangPickerItemXml(StringBuilder sb, int lcid, string url, bool selected)
	{
		if (sb == null)
		{
			return;
		}
		string queryLanguageDisplayName = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetQueryLanguageDisplayName(lcid);
		if (!string.IsNullOrEmpty(queryLanguageDisplayName) && !string.IsNullOrEmpty(url))
		{
			sb.Append("<");
			sb.Append("language");
			sb.Append(" title=\"");
			sb.Append(HttpEncodingUtility.HtmlAttributeEncode(queryLanguageDisplayName));
			sb.Append("\" url=\"");
			sb.Append(SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(url)));
			sb.Append("\" selected=\"");
			if (selected)
			{
				sb.Append("true");
			}
			else
			{
				sb.Append("false");
			}
			sb.Append("\"/>");
		}
	}
}

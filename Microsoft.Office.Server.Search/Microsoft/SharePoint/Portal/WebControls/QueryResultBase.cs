using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Data.OleDb;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Xml.Serialization;
using Microsoft.Office.Server.Search;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.Search;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>The QueryResultBase class implements the base class for Web Parts that handle search query results.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Guid("8d34a1f0-c76a-4286-8c70-f7e676c2703a")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:QueryResultBase")]
public abstract class QueryResultBase : DataResultBase, IDesignTimeHtmlProvider
{
	internal const string m_strRankSortBy = "\"urn:schemas.microsoft.com:fulltextqueryinfo:rank\" DESC";

	internal const string m_strSortByColumnTitlePrefix = "SPSSearchSortByColumnTitle";

	internal const int BestBetRankThreashhold = 900;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public const string SearchScopeCategories_ExcludeAll = "__excludeallcat__";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public const string SearchScopeCategories_IncludeChildren = "__includechildren__";

	internal bool m_bHasSubscribeRight;

	internal bool m_bHasSubscribeRightChecked;

	internal bool m_bQueryIssued;

	internal DataTable m_dtQueryResult;

	internal ArrayList m_rgDRQueryResult;

	internal string m_strSearchSummary = string.Empty;

	internal string m_strSpecialSearchSummary = string.Empty;

	internal string m_strSimplifiedSearchSummary = string.Empty;

	internal Microsoft.SharePoint.Portal.WebControls.SearchCommon.SearchScopeDescriptor[] m_rgScopeDescriptors;

	/// <summary>The m_strKeywords field of the QueryResultBase class contains keywords used in the query string.</summary>
	protected string m_strKeywords;

	protected string m_strContextSensitiveScopeRealName = string.Empty;

	internal string m_strSearchScopes = string.Empty;

	internal string m_strSearchByType = string.Empty;

	/// <summary>The m_bAllSearchSourcesSelected field of the QueryResultBase class is reserved for internal use only.</summary>
	protected bool m_bAllSearchSourcesSelected;

	internal string m_csQTSpecifierPrefix;

	internal string m_csQTSpecifierSuffix;

	internal string m_csQTResourceID;

	internal string m_strQueryInputs;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal string m_strQueryIssued;

	private string m_strQueryServerName;

	private string m_csQTKeywords = "keywordinput";

	private string m_csQTKeywordsNoBoundaryQuote = "keywordinputnoboundaryquote";

	private string m_csQTKeywordsForContains = "keywordinputforcontains";

	private string m_csQTUserIdentity = "useridentity";

	private string m_csQTQueryStringID = "querystring";

	private string m_csQTFormFieldID = "formfield";

	private string m_csQTOptionalWhereAndPart = "morewhereCondition";

	private string m_csQTSortby = "sort_by";

	private string m_csQTFPScopes = "scopecatalogs";

	private string m_csQTWPScopes = "sourcegroups";

	internal static string m_strHrefSizeSeparator = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(LocStringId.SearchResult_HrefSizeSeparator_Text);

	private bool m_bShowGroupSeeFullListLink;

	private string m_strBlockSeeFullListGroupByValueHiddenCtrlName;

	private string m_strBlockSeeFullListGroupByValue;

	private string m_strScriptNameOnGroupFullListLink;

	private string m_strQueryInputsHiddenCtrlName;

	private string m_strSavedQueryPartHiddenCtrlName;

	private string m_strSavedQueryPart;

	private string m_strWhereMoreConditionHiddenCtrlName;

	private string m_strWhereMoreCondition;

	private string m_strWhereMoreDescriptionHiddenCtrlName;

	private string m_strWhereMoreDescription;

	private ArrayList m_arrayListSelectedSearchScopes;

	private bool _DesignTimeUseNoResults = true;

	private bool _ShouldPrefixAndOnQueryWhereCondition = true;

	private bool _SupportCopySearchResult = true;

	private string _TargetPeoplePivotingPage = string.Empty;

	private string _QueryTemplateSelectPart = string.Empty;

	private string _QueryTemplateFromPart = string.Empty;

	private string _QueryTemplateWherePart = string.Empty;

	private string _QueryTemplateOrderByPart = string.Empty;

	private bool _EnableGroupSeeFullListLink;

	private bool _HasOwnQueryContext = true;

	private bool _RemoveDuplicateUrls;

	internal bool HasSubscribeRight => false;

	/// <summary>The SiteName property of the QueryResultBase class is reserved for internal use only.</summary>
	protected string SiteName
	{
		get
		{
			if (ViewState["_SiteName"] == null)
			{
				return null;
			}
			return ViewState["_SiteName"].ToString();
		}
		set
		{
			ViewState["_SiteName"] = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected string SearchScopes
	{
		get
		{
			if (ViewState["_SearchScopes"] == null)
			{
				return null;
			}
			return ViewState["_SearchScopes"].ToString();
		}
		set
		{
			ViewState["_SearchScopes"] = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected string DefaultScopes
	{
		get
		{
			if (ViewState["_DefaultScopes"] == null)
			{
				return null;
			}
			return ViewState["_DefaultScopes"].ToString();
		}
		set
		{
			ViewState["_DefaultScopes"] = value;
		}
	}

	internal bool DesignTimeUseNoResults
	{
		get
		{
			return _DesignTimeUseNoResults;
		}
		set
		{
			_DesignTimeUseNoResults = value;
		}
	}

	internal bool ShouldPrefixAndOnQueryWhereCondition
	{
		get
		{
			return _ShouldPrefixAndOnQueryWhereCondition;
		}
		set
		{
			_ShouldPrefixAndOnQueryWhereCondition = value;
		}
	}

	[Browsable(false)]
	[DefaultValue(false)]
	[WebPartStorage(Storage.Shared)]
	internal bool SupportSubscribe => false;

	[Browsable(false)]
	[DefaultValue(true)]
	[WebPartStorage(Storage.Shared)]
	internal bool SupportCopySearchResult
	{
		get
		{
			return _SupportCopySearchResult;
		}
		set
		{
			_SupportCopySearchResult = value;
		}
	}

	internal string TargetPeoplePivotingPage
	{
		get
		{
			if (string.IsNullOrEmpty(_TargetPeoplePivotingPage))
			{
				_TargetPeoplePivotingPage = Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeAttributeValueUrlInSearch(UserProfileGlobal.GetUserProfileURL("?user=", string.Empty), bCheckUri: true);
			}
			return _TargetPeoplePivotingPage;
		}
	}

	/// <summary>The QueryTemplateSelectPart property of the QueryResultBase class gets or sets the SELECT clause of the query template used by Web Parts that derive from this class.</summary>
	/// <returns>String that contains the SELECT clause of the query template used by Web Parts that derive from this class.</returns>
	[Browsable(false)]
	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string QueryTemplateSelectPart
	{
		get
		{
			return _QueryTemplateSelectPart;
		}
		set
		{
			_QueryTemplateSelectPart = value;
		}
	}

	/// <summary>The QueryTemplateFromPart property of the QueryResultBase class gets or sets the FROM clause of the query template used by Web Parts that derive from this class.</summary>
	/// <returns>String that contains the FROM clause of the query template used by Web Parts that derive from this class.</returns>
	[Browsable(false)]
	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string QueryTemplateFromPart
	{
		get
		{
			return _QueryTemplateFromPart;
		}
		set
		{
			_QueryTemplateFromPart = value;
		}
	}

	/// <summary>The QueryTemplateWherePart property of the QueryResultBase class gets or sets the WHERE clause of the query template used by Web Parts that derive from this class.</summary>
	/// <returns>String that contains the WHERE clause of the query template used by Web Parts that derive from this class.</returns>
	[Browsable(false)]
	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string QueryTemplateWherePart
	{
		get
		{
			return _QueryTemplateWherePart;
		}
		set
		{
			_QueryTemplateWherePart = value;
		}
	}

	/// <summary>The QueryTemplateOrderByPart property of the QueryResultBase class gets or sets the ORDER BY clause of the query template used by Web Parts that derive from this class.</summary>
	/// <returns>String that contains the ORDER BY clause of the query template used by Web Parts that derive from this class.</returns>
	[Browsable(false)]
	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string QueryTemplateOrderByPart
	{
		get
		{
			return _QueryTemplateOrderByPart;
		}
		set
		{
			_QueryTemplateOrderByPart = value;
		}
	}

	/// <summary>The QueryTemplate property of the QueryResultBase class gets the query template used by Web Parts that derive from this class.</summary>
	/// <returns>A string that contains the query template used by Web Parts that derive from this class.</returns>
	protected string QueryTemplate => QueryTemplateSelectPart + " " + QueryTemplateFromPart + " " + QueryTemplateWherePart + " " + QueryTemplateOrderByPart;

	[Browsable(false)]
	[DefaultValue(false)]
	[WebPartStorage(Storage.Shared)]
	internal bool EnableGroupSeeFullListLink
	{
		get
		{
			return _EnableGroupSeeFullListLink;
		}
		set
		{
			_EnableGroupSeeFullListLink = value;
		}
	}

	[Browsable(false)]
	[DefaultValue(true)]
	[WebPartStorage(Storage.Shared)]
	internal bool HasOwnQueryContext
	{
		get
		{
			return _HasOwnQueryContext;
		}
		set
		{
			_HasOwnQueryContext = value;
		}
	}

	internal bool RemoveDuplicateUrls
	{
		get
		{
			return _RemoveDuplicateUrls;
		}
		set
		{
			_RemoveDuplicateUrls = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public virtual void CreateCustomMenu()
	{
		Page.ClientScript.RegisterStartupScript(GetType(), "__Menu__", "<SCRIPT>\r\nctx = new ContextInfo();\r\nctx.ctxType = CTXTYPE_EDITMENU;\r\nctx.listBaseType = 0;\r\nctx.listTemplate = 301;\r\nctx.listName = '';\r\nctx.view = '';\r\nctx.listUrlDir = '';\r\nctx.HttpPath = '';\r\nctx.HttpRoot = '';\r\nctx.imagesPath = '\\u002f_layouts\\u002fimages\\u002f';\r\nctx.PortalUrl = '';\r\nctx.SendToLocationName = '';\r\nctx.SendToLocationUrl = '';\r\nctx.RecycleBinEnabled = -1;\r\nctx.OfficialFileName = '';\r\nctx.WriteSecurity = '1';\r\nctx.SiteTitle = '';\r\nctx.ListTitle = '';\r\nif (ctx.PortalUrl == '') ctx.PortalUrl = null;\r\nctx.displayFormUrl = '';\r\nctx.editFormUrl = '';\r\nctx.isWebEditorPreview = 0;\r\nctx.ctxId = 1;\r\ng_ViewIdToViewCounterMap[ '{5B760CA3-9E99-424B-B17F-5B69DAC72E43}' ]= 1;\r\nctx.CurrentUserId = 0;\r\n\r\nctx.isModerated = false;\r\n \r\nctx1 = ctx;\r\n</SCRIPT>");
	}

	/// <summary>The QueryResultBase constructor initializes a new instance of the QueryResultBase class.</summary>
	public QueryResultBase()
	{
		m_csQTResourceID = ppsr.m_csQTResourceID;
		m_csQTSpecifierPrefix = ppsr.m_csQTSpecifierPrefix;
		m_csQTSpecifierSuffix = ppsr.m_csQTSpecifierSuffix;
		base.TextForNoResults = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.QueryBase_WarningNoMatchingResults_Text);
	}

	private void SetGroupSeeFullListLinkStatus()
	{
		string curGroupByValue = GetCurGroupByValue();
		if (m_bRestartPaging || "None" == m_strBrowsedPageInfo || "Init" == m_strWhoFiredEvent || "Go" == m_strWhoFiredEvent)
		{
			m_strBlockSeeFullListGroupByValue = "None";
		}
		else if ("SeeFullListLink" == m_strWhoFiredEvent)
		{
			if ("None" == m_strBlockSeeFullListGroupByValue)
			{
				m_strBlockSeeFullListGroupByValue = curGroupByValue;
			}
			else
			{
				m_strBlockSeeFullListGroupByValue = m_strBlockSeeFullListGroupByValue + "," + curGroupByValue;
			}
		}
		m_bShowGroupSeeFullListLink = m_strBlockSeeFullListGroupByValue.IndexOf(curGroupByValue) < 0;
	}

	/// <summary>The OnInit method of the QueryResultBase class overrides the Microsoft.SharePoint.WebPartPages.WebPart.OnInit method. This method raises the System.Web.UI.Control.Init event that occurs as this Web Part is instantiated.</summary>
	/// <param name="sender">The sender of the event.</param>
	/// <param name="e">A System.EventArgs object that contains the event data.</param>
	protected override void OnInit(object sender, EventArgs e)
	{
		StopProcessingRequestIfNotNeeded();
		if (OutOfContext || (base.OnlyShowUpUnderPortalSite && !base.UnderPortalSite))
		{
			return;
		}
		DetermineTemplateMode();
		if (TemplateMode || m_error.IsFatal)
		{
			return;
		}
		try
		{
			m_strSavedQueryPartHiddenCtrlName = PrefixPartSpecificID("spssSQPH");
			if (Page.Request.Form[m_strSavedQueryPartHiddenCtrlName] != null)
			{
				m_strSavedQueryPart = Page.Request.Form[m_strSavedQueryPartHiddenCtrlName];
			}
			else
			{
				m_strSavedQueryPart = "None";
			}
			m_strWhereMoreConditionHiddenCtrlName = PrefixPartSpecificID("spssWMCH");
			if (Page.Request.Form[m_strWhereMoreConditionHiddenCtrlName] != null)
			{
				m_strWhereMoreCondition = Page.Request.Form[m_strWhereMoreConditionHiddenCtrlName].Replace("&apos;", "'");
			}
			else
			{
				m_strWhereMoreCondition = "None";
			}
			m_strWhereMoreDescriptionHiddenCtrlName = PrefixPartSpecificID("spssWMDH");
			if (Page.Request.Form[m_strWhereMoreDescriptionHiddenCtrlName] != null)
			{
				m_strWhereMoreDescription = Page.Request.Form[m_strWhereMoreDescriptionHiddenCtrlName].Replace("&apos", "'");
			}
			else
			{
				m_strWhereMoreDescription = "None";
			}
			m_strQueryInputsHiddenCtrlName = PrefixPartSpecificID("spssQI");
			if (Page.Request.Form[m_strQueryInputsHiddenCtrlName] != null)
			{
				m_strQueryInputs = Page.Request.Form[m_strQueryInputsHiddenCtrlName];
			}
			else
			{
				m_strQueryInputs = "None";
			}
			m_strBlockSeeFullListGroupByValueHiddenCtrlName = PrefixPartSpecificID("spssBSFL");
			if (Page.Request.Form[m_strBlockSeeFullListGroupByValueHiddenCtrlName] != null)
			{
				m_strBlockSeeFullListGroupByValue = Page.Request.Form[m_strBlockSeeFullListGroupByValueHiddenCtrlName];
			}
			else
			{
				m_strBlockSeeFullListGroupByValue = "None";
			}
			m_strScriptNameOnGroupFullListLink = "OnGFL";
			m_arrayListSelectedSearchScopes = null;
		}
		catch (HttpException)
		{
			return;
		}
		catch (Exception ex2)
		{
			m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Info, ex2.ToString());
		}
		base.OnInit(sender, e);
	}

	internal override void RetrieveCurPageInfo(bool bGoClicked)
	{
		if (!m_error.IsFatal)
		{
			if (EnableGroupSeeFullListLink)
			{
				SetGroupSeeFullListLinkStatus();
			}
			base.RetrieveCurPageInfo(bGoClicked);
		}
	}

	private string GetValidIntegerInputForSearchByDate(string input)
	{
		if (string.IsNullOrEmpty(input))
		{
			return string.Empty;
		}
		input = input.Trim();
		if (input.Length > 2)
		{
			input = input.Substring(0, 2);
		}
		if (string.IsNullOrEmpty(input))
		{
			return string.Empty;
		}
		try
		{
			return uint.Parse(input, NumberFormatInfo.CurrentInfo).ToString(NumberFormatInfo.CurrentInfo);
		}
		catch
		{
			m_error.AddEncodedMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Fatal, SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_AdvErrorInputInt_Label)).Replace("%1", "<B>" + SPHttpUtility.HtmlEncode(input) + "</B>"));
			return string.Empty;
		}
	}

	private string GetSearchQueryForDocumentsBy(string author)
	{
		if (author != null)
		{
			author = author.Trim();
			if (author.Length > 0)
			{
				if (author.Length > 100)
				{
					author = author.Substring(0, 100);
				}
				return "\"urn:schemas-microsoft-com:office:office#Author\"='" + author.Replace("'", "''") + "'";
			}
		}
		return string.Empty;
	}

	private string GetSearchQueryForProperty(string propertyUri, string op, string propertyValue, string conditionAndOr)
	{
		if (propertyValue.Length > 100)
		{
			propertyValue = propertyValue.Substring(0, 100);
		}
		if (propertyUri == null || propertyUri.Length < 2)
		{
			return string.Empty;
		}
		string result = string.Empty;
		string text = propertyUri.Substring(1).Replace("\"", "\\\"");
		if ("DAV:href" == text || "urn:schemas.microsoft.com:fulltextqueryinfo:sitename" == text || "urn:schemas-microsoft-com:sharepoint:portal:area:CategoryUrlNavigation" == text || Microsoft.SharePoint.Portal.Search.Defaults.ParentNameURI == text)
		{
			propertyValue = PortalApplication.GetCanonicalUrl(propertyValue);
		}
		if ("Contains" == op)
		{
			result = " Contains(\"" + text + "\", '\"" + RemoveQueryPatternCharacters(propertyValue).Replace("\"", " ").Replace("'", "''") + "\"') ";
		}
		else
		{
			char c = propertyUri[0];
			if (c <= 'I')
			{
				switch (c)
				{
				case 'B':
					goto IL_01df;
				case 'I':
					goto IL_0228;
				case 'D':
					goto IL_02c0;
				}
			}
			else
			{
				if (c == 'M')
				{
					result = "\"" + text + "\"" + op + "some array['" + propertyValue.Replace("'", "''").Trim() + "']";
					goto IL_0473;
				}
				_ = 83;
			}
			result = "\"" + text + "\"" + op + "'" + propertyValue.Replace("'", "''").Trim() + "'";
		}
		goto IL_0473;
		IL_0473:
		return result;
		IL_0228:
		string text2 = "";
		try
		{
			text2 = int.Parse(propertyValue, NumberFormatInfo.CurrentInfo).ToString(NumberFormatInfo.CurrentInfo);
		}
		catch
		{
			m_error.AddEncodedMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Fatal, SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_AdvErrorInputInt_Label)).Replace("%1", "<B>" + SPHttpUtility.HtmlEncode(propertyValue) + "</B>"));
			goto IL_0473;
		}
		result = "\"" + text + "\"" + op + text2;
		goto IL_0473;
		IL_02c0:
		DateTime dateTime = DateTime.Today;
		bool flag = false;
		try
		{
			dateTime = ((m_si == null) ? DateTime.Parse(propertyValue, DateTimeFormatInfo.CurrentInfo) : m_si.ParseDateToSiteTime(propertyValue));
			if (dateTime.Hour != 0 || dateTime.Minute != 0 || dateTime.Second != 0 || dateTime.Millisecond != 0)
			{
				flag = true;
			}
		}
		catch
		{
			flag = true;
		}
		if (!flag)
		{
			DateTime dt = ((m_si == null) ? dateTime : m_si.ToUniversalTime(dateTime));
			result = ((!("=" == op)) ? ("\"" + text + "\"" + op + ConvertDateTimeToQuerySyntaxWithSingleQuote(dt)) : ("(\"" + text + "\">=" + ConvertDateTimeToQuerySyntaxWithSingleQuote(dt) + " AND \"" + text + "\"<" + ConvertDateTimeToQuerySyntaxWithSingleQuote(dt.AddDays(1.0)) + ")"));
		}
		else
		{
			DateTime dtInSiteTimeZone = new DateTime(1999, 12, 31);
			m_error.AddEncodedMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Fatal, SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_AdvErrorInputDate_Label)).Replace("%1", "<B>" + SPHttpUtility.HtmlEncode(propertyValue) + "</B>").Replace("%2", (m_si == null) ? SPHttpUtility.HtmlEncode(dtInSiteTimeZone.ToShortDateString()) : SPHttpUtility.HtmlEncode(m_si.FormatShortDateFromSiteTime(dtInSiteTimeZone))));
		}
		goto IL_0473;
		IL_01df:
		if ("isTrue" == op)
		{
			result = "\"" + text + "\" = 1";
		}
		else if ("isFalse" == op)
		{
			result = "NOT \"" + text + "\" = 1";
		}
		goto IL_0473;
	}

	internal override void GenerateQuery()
	{
		StopProcessingRequestIfNotNeeded();
		if (m_error.IsFatal)
		{
			return;
		}
		m_strQueryIssued = null;
		string text = Page.Request.Form["MSSPSKeywordScopeFrom"];
		if (HasOwnQueryContext)
		{
			RetrieveCurPageInfo(bGoClicked: false);
			m_strQueryIssued = GenerateQueryString(m_strKeywords, m_arrayListSelectedSearchScopes, text, out m_strSavedQueryPart);
			DateTime now = DateTime.Now;
			m_objQueryHandle = IssueQuery(m_strQueryIssued, m_startRowsForIssueQuery, m_endRowsOfCurrentPage + 2);
			m_queryDuration += DateTime.Now - now;
		}
		else if (text != null && "None" != text)
		{
			m_strWhereMoreCondition = "None";
			RetrieveCurPageInfo(bGoClicked: true);
			m_strKeywords = null;
			m_arrayListSelectedSearchScopes = null;
			string text2 = string.Empty;
			char[] array = new char[1];
			char[] array2 = new char[1];
			char[] array3 = new char[1];
			array[0] = '=';
			array2[0] = ',';
			array3[0] = ';';
			string[] array4 = text.Split(array3);
			string strMoreWhereConditions = string.Empty;
			string empty = string.Empty;
			string text3 = string.Empty;
			string text4 = string.Empty;
			string text5 = string.Empty;
			string text6 = string.Empty;
			string[] array5 = null;
			string[] array6 = null;
			for (int i = 0; i < array4.Length; i++)
			{
				string text7 = array4[i].Trim();
				if (string.IsNullOrEmpty(text7))
				{
					continue;
				}
				string[] array7 = text7.Split(array);
				if (array7.Length <= 1)
				{
					continue;
				}
				switch (array7[0])
				{
				case "SiteName":
					array7[1] = Microsoft.SharePoint.Portal.WebControls.SearchCommon.DecodeForHtmlStringArray(array7[1]);
					if (SiteName != array7[1])
					{
						m_rgScopeDescriptors = null;
						SiteName = array7[1];
					}
					break;
				case "SearchScopes":
					array7[1] = Microsoft.SharePoint.Portal.WebControls.SearchCommon.DecodeForHtmlStringArray(array7[1]);
					if (SearchScopes != array7[1])
					{
						SearchScopes = array7[1];
						m_rgScopeDescriptors = null;
					}
					break;
				case "DefaultScopes":
					array7[1] = Microsoft.SharePoint.Portal.WebControls.SearchCommon.DecodeForHtmlStringArray(array7[1]);
					if (DefaultScopes != array7[1])
					{
						DefaultScopes = array7[1];
						m_rgScopeDescriptors = null;
					}
					break;
				case "SBoxId":
					m_strKeywords = Page.Request.Form[array7[1]];
					break;
				case "SSDDLId":
					text6 = Page.Request.Form[array7[1]];
					break;
				case "SSCheckBoxIds":
					array5 = array7[1].Split(array2[0]);
					break;
				case "SScopeIdsSelected":
					array6 = array7[1].Split(array2[0]);
					break;
				case "SBWhereANDCBV":
					text2 = Page.Request.Form[array7[1]];
					break;
				case "SBByType":
					if (Page.Request.Form[array7[1]] != null)
					{
						string text10 = Page.Request.Form[array7[1]];
						if (Microsoft.SharePoint.Portal.WebControls.SearchByType.MaxValue.ToString() != text10)
						{
							string whereConditionForSearchByType = GetWhereConditionForSearchByType(text10);
							AddMoreWhereCondition(ref strMoreWhereConditions, whereConditionForSearchByType);
							text4 = Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeForUICustomizableStringArray(text10);
						}
					}
					break;
				case "SBdateIds":
				{
					string[] array8 = array7[1].Split(array2[0]);
					if (array8.Length >= 3 && !string.IsNullOrEmpty(Page.Request.Form[array8[1]]))
					{
						AddMoreWhereCondition(ref strMoreWhereConditions, "\"" + Page.Request.Form[array8[0]] + "\" > DateAdd(" + Page.Request.Form[array8[2]] + ", -" + GetValidIntegerInputForSearchByDate(Page.Request.Form[array8[1]]) + ", GetGMTDate())");
						string text8 = ((!string.IsNullOrEmpty(text5)) ? GetLocResourceString(LocStringId.QueryBase_SearchQuerySummaryMultiWherePartAnd_Text) : GetLocResourceString(LocStringId.QueryBase_SearchQuerySummaryWhereWord_Text));
						string text9 = ((Page.Request.Form[array8[0]] == "DAV:getlastmodified") ? Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_AdvDateModified_Label) : Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_AdvDateCreated_Label));
						string locResourceString = GetLocResourceString((LocStringId)Enum.Parse(typeof(LocStringId), "QueryBase_SearchQuerySummaryWherePartDate" + Page.Request.Form[array8[2]] + "_Text"));
						text3 = Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeForUICustomizableStringArray(Page.Request.Form[array8[0]]) + "," + Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeForUICustomizableStringArray(Page.Request.Form[array8[1]]) + "," + Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeForUICustomizableStringArray(Page.Request.Form[array8[2]]) + ",";
						text5 += Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeForUICustomizableStringArray(text8.Replace("%1", locResourceString.Replace("%1", text9.ToLower(CultureInfo.InvariantCulture)).Replace("%2", Page.Request.Form[array8[1]].Trim())));
					}
					break;
				}
				}
			}
			if (m_rgScopeDescriptors == null)
			{
				m_rgScopeDescriptors = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetScopeCatalogs(SiteName, SearchScopes, DefaultScopes, bNeedQPCatalogScopes: true, m_error, HttpContext.Current.Cache);
			}
			if (m_error.IsFatal)
			{
				m_objQueryHandle = null;
				return;
			}
			if (!string.IsNullOrEmpty(text6))
			{
				array5 = new string[1] { text6 };
				array6 = new string[1] { text6 };
			}
			if (array5 != null && m_rgScopeDescriptors != null)
			{
				for (int j = 0; j < m_rgScopeDescriptors.Length; j++)
				{
					for (int k = 0; k < array5.Length; k++)
					{
						if (array5[k].IndexOf(Microsoft.SharePoint.Portal.WebControls.SearchCommon.HashString(m_rgScopeDescriptors[j].strScopeName)) < 0)
						{
							continue;
						}
						if (Page.Request.Form[array5[k]] != null)
						{
							if (m_arrayListSelectedSearchScopes == null)
							{
								m_arrayListSelectedSearchScopes = new ArrayList();
							}
							m_arrayListSelectedSearchScopes.Add(m_rgScopeDescriptors[j].strScopeID);
						}
						break;
					}
				}
			}
			if (array6 != null && m_rgScopeDescriptors != null)
			{
				for (int j = 0; j < m_rgScopeDescriptors.Length; j++)
				{
					for (int k = 0; k < array6.Length; k++)
					{
						if (array6[k].IndexOf(Microsoft.SharePoint.Portal.WebControls.SearchCommon.HashString(m_rgScopeDescriptors[j].strScopeName)) >= 0)
						{
							if (m_arrayListSelectedSearchScopes == null)
							{
								m_arrayListSelectedSearchScopes = new ArrayList();
							}
							m_arrayListSelectedSearchScopes.Add(m_rgScopeDescriptors[j].strScopeID);
							break;
						}
					}
				}
			}
			if (!string.IsNullOrEmpty(text2) && "None" != text2)
			{
				m_arrayListSelectedSearchScopes = null;
				m_strQueryIssued = GenerateQueryString(m_strKeywords, m_arrayListSelectedSearchScopes, text2, out m_strSavedQueryPart);
			}
			else
			{
				m_strQueryIssued = GenerateQueryString(m_strKeywords, m_arrayListSelectedSearchScopes, strMoreWhereConditions, out m_strSavedQueryPart);
			}
			DateTime now = DateTime.Now;
			m_objQueryHandle = IssueQuery(m_strQueryIssued, m_startRowsForIssueQuery, m_endRowsOfCurrentPage + 2);
			m_queryDuration += DateTime.Now - now;
			m_strQueryInputs = Microsoft.SharePoint.Portal.WebControls.SearchCommon.PackOneUrlQueryString("k", m_strKeywords);
			if (m_arrayListSelectedSearchScopes != null)
			{
				m_strQueryInputs += Microsoft.SharePoint.Portal.WebControls.SearchCommon.PackOneUrlQueryString("s", Microsoft.SharePoint.Portal.WebControls.SearchCommon.PackArrayToString(m_arrayListSelectedSearchScopes));
			}
			if (!string.IsNullOrEmpty(strMoreWhereConditions))
			{
				if (!string.IsNullOrEmpty(empty))
				{
					m_strQueryInputs += Microsoft.SharePoint.Portal.WebControls.SearchCommon.PackOneUrlQueryString("pt", empty);
				}
				if (!string.IsNullOrEmpty(text3))
				{
					m_strQueryInputs += Microsoft.SharePoint.Portal.WebControls.SearchCommon.PackOneUrlQueryString("d", text3);
				}
				if (!string.IsNullOrEmpty(text4))
				{
					m_strQueryInputs += Microsoft.SharePoint.Portal.WebControls.SearchCommon.PackOneUrlQueryString("tp", text4);
				}
				m_strQueryInputs += Microsoft.SharePoint.Portal.WebControls.SearchCommon.PackOneUrlQueryString("wd", text5);
			}
			if (!string.IsNullOrEmpty(text2) && "None" != text2)
			{
				m_strQueryInputs += Microsoft.SharePoint.Portal.WebControls.SearchCommon.PackOneUrlQueryString("wo", text2);
			}
		}
		else if ("GET" == Page.Request.HttpMethod.ToUpper(CultureInfo.InvariantCulture))
		{
			m_strWhereMoreCondition = "None";
			RetrieveCurPageInfo(bGoClicked: true);
			int num = SPAlternateUrl.ContextUri.AbsoluteUri.IndexOf("?");
			if (num <= 0)
			{
				m_strQueryInputs = string.Empty;
				return;
			}
			m_strQueryInputs = SPAlternateUrl.ContextUri.AbsoluteUri.Substring(num + 1);
			m_strKeywords = null;
			m_arrayListSelectedSearchScopes = null;
			string text11 = string.Empty;
			string strMoreWhereConditions2 = string.Empty;
			if (Page.Request.QueryString["sn"] != null && SiteName != Page.Request.QueryString["sn"])
			{
				SiteName = Page.Request.QueryString["sn"];
				m_rgScopeDescriptors = null;
			}
			if (m_rgScopeDescriptors == null)
			{
				m_rgScopeDescriptors = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetScopeCatalogs(SiteName, SearchScopes, DefaultScopes, bNeedQPCatalogScopes: true, m_error, HttpContext.Current.Cache);
			}
			if (m_error.IsFatal)
			{
				m_objQueryHandle = null;
				return;
			}
			if (Page.Request.QueryString["k"] != null)
			{
				m_strKeywords = Page.Request.QueryString["k"];
			}
			if (Page.Request.QueryString["s"] != null && m_rgScopeDescriptors != null)
			{
				ArrayList arrayList = Microsoft.SharePoint.Portal.WebControls.SearchCommon.SplitDecodeStringToArray(Page.Request.QueryString["s"]);
				if (arrayList != null && arrayList.Count > 0)
				{
					for (int j = 0; j < m_rgScopeDescriptors.Length; j++)
					{
						if (arrayList.Contains(m_rgScopeDescriptors[j].strScopeName))
						{
							if (m_arrayListSelectedSearchScopes == null)
							{
								m_arrayListSelectedSearchScopes = new ArrayList();
							}
							m_arrayListSelectedSearchScopes.Add(m_rgScopeDescriptors[j].strScopeID);
						}
					}
				}
			}
			if (Page.Request.QueryString["rs"] != null)
			{
				m_strContextSensitiveScopeRealName = Page.Request.QueryString["rs"];
			}
			if (Page.Request.QueryString["w"] != null)
			{
				strMoreWhereConditions2 = Page.Request.QueryString["w"];
			}
			if (Page.Request.QueryString["pt"] != null)
			{
				string[] array9 = new string[3];
				ArrayList arrayList2 = Microsoft.SharePoint.Portal.WebControls.SearchCommon.SplitDecodeStringToArray(Page.Request.QueryString["pt"]);
				for (int i = 0; i < 3; i++)
				{
					array9[i] = string.Empty;
					if (arrayList2.Count >= 4 * i + 3)
					{
						array9[i] = GetSearchQueryForProperty(arrayList2[i * 4].ToString(), arrayList2[i * 4 + 1].ToString(), arrayList2[i * 4 + 2].ToString(), arrayList2[i * 4 + 3].ToString());
					}
				}
				string strMoreWhereConditions3 = string.Empty;
				for (int i = 0; i < 3; i++)
				{
					if (!string.IsNullOrEmpty(array9[i]))
					{
						AddMoreWhereCondition(ref strMoreWhereConditions3, array9[i], arrayList2[3].ToString());
					}
				}
				if (!string.IsNullOrEmpty(strMoreWhereConditions3))
				{
					AddMoreWhereCondition(ref strMoreWhereConditions2, strMoreWhereConditions3);
				}
			}
			if (Page.Request.QueryString["tp"] != null)
			{
				string strType = Page.Request.QueryString["tp"];
				AddMoreWhereCondition(ref strMoreWhereConditions2, GetWhereConditionForSearchByType(strType));
			}
			if (Page.Request.QueryString["d"] != null)
			{
				ArrayList arrayList3 = Microsoft.SharePoint.Portal.WebControls.SearchCommon.SplitDecodeStringToArray(Page.Request.QueryString["d"]);
				if (arrayList3.Count >= 3 && !string.IsNullOrEmpty((string)arrayList3[1]))
				{
					AddMoreWhereCondition(ref strMoreWhereConditions2, "\"" + arrayList3[0].ToString() + "\" > DateAdd(" + arrayList3[2].ToString() + ", -" + GetValidIntegerInputForSearchByDate(arrayList3[1].ToString()) + ", GetGMTDate())");
				}
			}
			if (Page.Request.QueryString["db"] != null)
			{
				AddMoreWhereCondition(ref strMoreWhereConditions2, GetSearchQueryForDocumentsBy(Page.Request.QueryString["db"]));
			}
			_ = Page.Request.QueryString["pf"];
			if (Page.Request.QueryString["wo"] != null)
			{
				text11 = Page.Request.QueryString["wo"];
			}
			if (!string.IsNullOrEmpty(text11) && "None" != text11)
			{
				m_arrayListSelectedSearchScopes = null;
				m_strQueryIssued = GenerateQueryString(m_strKeywords, m_arrayListSelectedSearchScopes, text11, out m_strSavedQueryPart);
			}
			else
			{
				m_strQueryIssued = GenerateQueryString(m_strKeywords, m_arrayListSelectedSearchScopes, strMoreWhereConditions2, out m_strSavedQueryPart);
			}
			DateTime now = DateTime.Now;
			m_objQueryHandle = IssueQuery(m_strQueryIssued, m_startRowsForIssueQuery, m_endRowsOfCurrentPage + 2);
			m_queryDuration += DateTime.Now - now;
		}
		else
		{
			RetrieveCurPageInfo(bGoClicked: false);
			if (m_strSavedQueryPart != null && "None" != m_strSavedQueryPart)
			{
				m_strQueryIssued = ComposeQueryFromSaved(m_strSavedQueryPart);
				DateTime now = DateTime.Now;
				m_objQueryHandle = IssueQuery(m_strQueryIssued, m_startRowsForIssueQuery, m_endRowsOfCurrentPage + 2);
				m_queryDuration += DateTime.Now - now;
			}
		}
		m_bQueryIssued = !HasOwnQueryContext && m_strSavedQueryPart != "None" && null != m_strQueryIssued;
	}

	internal virtual string RealizeQueryString(string strQuery)
	{
		return strQuery;
	}

	private string GetWhereConditionForSearchByType(string strType)
	{
		return Microsoft.SharePoint.Portal.WebControls.SearchCommon.TranslateToSearchByType(strType) switch
		{
			Microsoft.SharePoint.Portal.WebControls.SearchByType.Document => "\"urn:schemas.microsoft.com:sharepoint:portal:isdocument\" = 1", 
			Microsoft.SharePoint.Portal.WebControls.SearchByType.Category => "\"DAV:contentclass\" = 'urn:content-classes:SPSCategory'", 
			Microsoft.SharePoint.Portal.WebControls.SearchByType.Listing => "((\"DAV:contentclass\" = 'urn:content-classes:SPSListing') OR (\"DAV:contentclass\" = 'urn:content-classes:SPSPersonListing') OR (\"DAV:contentclass\" = 'urn:content-classes:SPSTextListing') OR (\"DAV:contentclass\" = 'urn:content-classes:SPSSiteListing')) ", 
			Microsoft.SharePoint.Portal.WebControls.SearchByType.Person => "\"DAV:contentclass\" = 'urn:content-class:SPSPeople'", 
			Microsoft.SharePoint.Portal.WebControls.SearchByType.PictureLibrary => "\"DAV:contentclass\" = 'STS_List_PictureLibrary'", 
			Microsoft.SharePoint.Portal.WebControls.SearchByType.DocLibrary => "\"DAV:contentclass\" = 'STS_List_DocumentLibrary'", 
			Microsoft.SharePoint.Portal.WebControls.SearchByType.Picture => "\"DAV:contentclass\" = 'STS_ListItem_PictureLibrary'", 
			Microsoft.SharePoint.Portal.WebControls.SearchByType.STSLists => "\"DAV:contentclass\" like 'STS_List%'AND (NOT \"DAV:contentclass\" = 'STS_List_DocumentLibrary')AND (NOT \"DAV:contentclass\" = 'STS_ListItem_DocumentLibrary')AND (NOT \"DAV:contentclass\" = 'STS_ListItem_PictureLibrary')AND (NOT \"DAV:contentclass\" = 'STS_List_PictureLibrary')", 
			_ => string.Empty, 
		};
	}

	private void AddMoreWhereCondition(ref string strMoreWhereConditions, string strNewCondition)
	{
		AddMoreWhereCondition(ref strMoreWhereConditions, strNewCondition, "AND");
	}

	private void AddMoreWhereCondition(ref string strMoreWhereConditions, string strNewCondition, string strAndOr)
	{
		if (!string.IsNullOrEmpty(strMoreWhereConditions))
		{
			strMoreWhereConditions = strMoreWhereConditions + " " + strAndOr + " ";
		}
		strMoreWhereConditions = strMoreWhereConditions + " (" + strNewCondition + ") ";
	}

	private string BuildScopeInFromAndWherePart(string queryString, ArrayList rgScopeList)
	{
		queryString = queryString.Replace(m_csQTSpecifierPrefix + m_csQTFPScopes + m_csQTSpecifierSuffix, " FROM scope() ");
		queryString = ReplaceScopeInWherePart(queryString, rgScopeList);
		return queryString;
	}

	private string ReplaceScopeInWherePart(string queryString, ArrayList scopes)
	{
		StringBuilder stringBuilder = AcquireStringBuilder(128);
		int num = 0;
		if (scopes != null)
		{
			foreach (string scope in scopes)
			{
				if (num > 0)
				{
					stringBuilder.Append(" OR ");
				}
				stringBuilder.Append("Scope = ");
				stringBuilder.Append(scope);
				num++;
			}
		}
		if (scopes == null)
		{
			string newValue = "";
			queryString = queryString.Replace("AND (" + m_csQTSpecifierPrefix + m_csQTWPScopes + m_csQTSpecifierSuffix + ")", newValue).Replace("(" + m_csQTSpecifierPrefix + m_csQTWPScopes + m_csQTSpecifierSuffix + ")", newValue);
		}
		else
		{
			queryString = queryString.Replace(m_csQTSpecifierPrefix + m_csQTWPScopes + m_csQTSpecifierSuffix, stringBuilder.ToString());
			if (num > 0)
			{
				ShouldPrefixAndOnQueryWhereCondition = true;
			}
		}
		ReleaseStringBuilder(stringBuilder);
		return queryString;
	}

	private string RemoveQueryPatternCharacters(string userInput)
	{
		return userInput.Replace('*', ' ');
	}

	/// <param name="objectDataRow">A DataRow object that represents the item in the result set containing the desired title value.</param>
	/// <param name="strFirstTryUri">A string that contains the name of the column in the result set to use as the title.</param>
	/// <param name="strBackupTitle">A string that contains a default title.</param>
	protected internal string GetSearchDisplayTitle(DataRow objectDataRow, string strFirstTryUri, string strBackupTitle)
	{
		object obj = (IsResultTableContainsColumn(strFirstTryUri) ? GetDataRowColumnValue(objectDataRow, strFirstTryUri) : null);
		if (obj != null && DBNull.Value != obj && !string.IsNullOrEmpty(obj.ToString().Trim()))
		{
			return obj.ToString();
		}
		obj = null;
		if (IsResultTableContainsColumn("DAV:displayname"))
		{
			obj = GetDataRowColumnValue(objectDataRow, "DAV:displayname");
		}
		if (obj != null && DBNull.Value != obj && !string.IsNullOrEmpty(obj.ToString().Trim()))
		{
			return obj.ToString();
		}
		return strBackupTitle;
	}

	/// <summary>The GenerateQueryString method of the QueryResultBase class processes the query template and replaces placeholders with run-time values.</summary>
	/// <returns>String that contains the resulting query.</returns>
	/// <param name="strKeyword">Keywords to include in the query.</param>
	/// <param name="rgScopeList">An array of search scopes to include in the query.</param>
	/// <param name="strWhereAndPart">WHERE clause to include in the query.</param>
	/// <param name="strSavedQuery">Out parameter that receives the resulting query.</param>
	protected virtual string GenerateQueryString(string strKeyword, ArrayList rgScopeList, string strWhereAndPart, out string strSavedQuery)
	{
		if (QueryTemplate == null || QueryTemplate.Trim().Length <= 0)
		{
			strSavedQuery = RealizeQueryString(null);
			return ComposeQueryFromSaved(strSavedQuery);
		}
		if (strKeyword != null)
		{
			strKeyword = strKeyword.Replace("'", "''").Trim();
			if (strKeyword.Length > 300)
			{
				strKeyword = strKeyword.Substring(0, 300);
			}
		}
		if (string.IsNullOrEmpty(strKeyword) && string.IsNullOrEmpty(strWhereAndPart))
		{
			if (!HasOwnQueryContext)
			{
				m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Fatal, Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_SearchBoxAlertUserInput_Label));
			}
			strSavedQuery = null;
			return null;
		}
		string text = QueryTemplate.Trim().Replace("''", "'");
		text = text.Replace(m_csQTSpecifierPrefix + m_csQTKeywords + m_csQTSpecifierSuffix, strKeyword);
		text = text.Replace(m_csQTSpecifierPrefix + m_csQTKeywordsNoBoundaryQuote + m_csQTSpecifierSuffix, Microsoft.SharePoint.Portal.WebControls.SearchCommon.TrimOneBoundaryQuote(strKeyword));
		text = text.Replace(m_csQTSpecifierPrefix + m_csQTKeywordsForContains + m_csQTSpecifierSuffix, (strKeyword == null) ? null : RemoveQueryPatternCharacters(strKeyword).Replace("\"", "\"\""));
		text = text.Replace(m_csQTSpecifierPrefix + m_csQTUserIdentity + m_csQTSpecifierSuffix, HttpContext.Current.User.Identity.Name);
		if (text.IndexOf(m_csQTSpecifierPrefix + "mapAccount" + m_csQTSpecifierSuffix) > 0)
		{
			string text2 = string.Empty;
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader();
			if (profileLoader != null)
			{
				UserProfile userProfile = profileLoader.GetUserProfile();
				text2 = (string)userProfile["PreferredName"].Value;
			}
			text = text.Replace(m_csQTSpecifierPrefix + "mapAccount" + m_csQTSpecifierSuffix, text2.Replace("'", "''"));
		}
		if (text.IndexOf(m_csQTSpecifierPrefix + m_csQTFPScopes + m_csQTSpecifierSuffix) >= 0 || text.IndexOf(m_csQTSpecifierPrefix + m_csQTWPScopes + m_csQTSpecifierSuffix) >= 0)
		{
			text = BuildScopeInFromAndWherePart(text, rgScopeList);
		}
		int startIndex = 0;
		while ((startIndex = text.IndexOf(m_csQTSpecifierPrefix + m_csQTQueryStringID + "(", startIndex)) >= 0)
		{
			int num = text.IndexOf(")" + m_csQTSpecifierSuffix, startIndex);
			if (num >= 0)
			{
				int num2 = startIndex + m_csQTSpecifierPrefix.Length + m_csQTQueryStringID.Length + "(".Length;
				string text3 = text.Substring(num2, num - num2);
				text = text.Replace(m_csQTSpecifierPrefix + m_csQTQueryStringID + "(" + text3 + ")" + m_csQTSpecifierSuffix, Page.Request.QueryString[text3]);
				startIndex += Page.Request.QueryString[text3].Length;
			}
			else
			{
				startIndex++;
			}
		}
		startIndex = 0;
		while ((startIndex = text.IndexOf(m_csQTSpecifierPrefix + m_csQTFormFieldID + "(", startIndex)) >= 0)
		{
			int num = text.IndexOf(")" + m_csQTSpecifierSuffix, startIndex);
			if (num >= 0)
			{
				int num2 = startIndex + m_csQTSpecifierPrefix.Length + m_csQTFormFieldID.Length + "(".Length;
				string text3 = text.Substring(num2, num - num2);
				text = text.Replace(m_csQTSpecifierPrefix + m_csQTFormFieldID + "(" + text3 + ")" + m_csQTSpecifierSuffix, Page.Request.Form[text3]);
				startIndex += Page.Request.Form[text3].Length;
			}
			else
			{
				startIndex++;
			}
		}
		if (strWhereAndPart != null && string.Empty != strWhereAndPart.Trim() && strWhereAndPart.Trim() != "None")
		{
			text = text.Replace(m_csQTSpecifierPrefix + m_csQTOptionalWhereAndPart + m_csQTSpecifierSuffix, (ShouldPrefixAndOnQueryWhereCondition ? " AND (" : "(") + strWhereAndPart + ")" + m_csQTSpecifierPrefix + m_csQTOptionalWhereAndPart + m_csQTSpecifierSuffix);
			ShouldPrefixAndOnQueryWhereCondition = true;
		}
		text = RealizeResourceIDs(text);
		strSavedQuery = RealizeQueryString(text);
		return ComposeQueryFromSaved(strSavedQuery);
	}

	internal virtual string ComposeQueryFromSaved(string strSavedQuery)
	{
		if (string.IsNullOrEmpty(strSavedQuery))
		{
			return strSavedQuery;
		}
		if (strSavedQuery.IndexOf(m_csQTSpecifierPrefix + m_csQTOptionalWhereAndPart + m_csQTSpecifierSuffix) >= 0 && m_strWhereMoreCondition != null && m_strWhereMoreCondition != "None")
		{
			strSavedQuery = strSavedQuery.Replace(m_csQTSpecifierPrefix + m_csQTOptionalWhereAndPart + m_csQTSpecifierSuffix, " AND (" + m_strWhereMoreCondition + ")" + m_csQTSpecifierPrefix + m_csQTOptionalWhereAndPart + m_csQTSpecifierSuffix);
			int num = m_strQueryInputs.IndexOf("w=");
			int num2;
			if (num >= 0)
			{
				string text = Microsoft.SharePoint.Portal.WebControls.SearchCommon.PackOneUrlQueryStringValue(" AND (" + m_strWhereMoreCondition + ")");
				num2 = m_strQueryInputs.IndexOf("&", num);
				if (num2 > 0)
				{
					m_strQueryInputs = m_strQueryInputs.Insert(num2, text);
				}
				else
				{
					m_strQueryInputs += text;
				}
			}
			else
			{
				m_strQueryInputs += Microsoft.SharePoint.Portal.WebControls.SearchCommon.PackOneUrlQueryString("w", "(" + m_strWhereMoreCondition + ")");
			}
			num2 = m_strQueryInputs.IndexOf("wd=");
			if (num2 > 0)
			{
				num2 = m_strQueryInputs.IndexOf("&", num2);
				string text = Microsoft.SharePoint.Portal.WebControls.SearchCommon.PackOneUrlQueryStringValue(GetLocResourceString(LocStringId.QueryBase_SearchQuerySummaryMultiWherePartAnd_Text).Replace("%1", m_strWhereMoreDescription));
				if (num2 > 0)
				{
					m_strQueryInputs = m_strQueryInputs.Insert(num2, text);
				}
				else
				{
					m_strQueryInputs += text;
				}
			}
			else
			{
				m_strQueryInputs += Microsoft.SharePoint.Portal.WebControls.SearchCommon.PackOneUrlQueryString("wd", GetLocResourceString(LocStringId.QueryBase_SearchQuerySummaryWhereWord_Text).Replace("%1", m_strWhereMoreDescription));
			}
		}
		return strSavedQuery.Replace(m_csQTSpecifierPrefix + m_csQTSortby + m_csQTSpecifierSuffix, m_strCurrentSortBy).Replace(m_csQTSpecifierPrefix + m_csQTOptionalWhereAndPart + m_csQTSpecifierSuffix, "");
	}

	internal override bool IsResultTableContainsColumn(string colName)
	{
		return m_dtQueryResult.Columns.Contains(colName);
	}

	/// <summary>Converts the contents of a System.Data.IDataReader interface to a System.Data.DataSet.</summary>
	/// <returns>A System.Data.DataSet.</returns>
	/// <param name="dataReader">An object implementing the System.Data.IDataReader interface.</param>
	public static DataSet ConvertIDataReaderToDataSet(IDataReader dataReader)
	{
		DataSet dataSet = new DataSet();
		dataSet.Locale = CultureInfo.InvariantCulture;
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		DataReaderAdapter dataReaderAdapter = new DataReaderAdapter();
		dataReaderAdapter.FillFromReader(dataTable, dataReader);
		dataSet.Tables.Add(dataTable);
		return dataSet;
	}

	/// <summary>The IssueQuery method of the QueryResultBase class executes the specified query. Returns a unique identifier for the query in the case of an asychronous query. Returns a DataSet with the query results if the query is executed without errors; otherwise, it returns null.</summary>
	/// <returns>An object that represents the unique identifier for this query if you specify an asynchronous query. This object can be cast to a DataSet object that contains the result set. The object is null if the query encountered execution errors.</returns>
	/// <param name="strQuery">Query string to execute. </param>
	/// <param name="startRowIndex">Minimum row number to return. The default is 0.</param>
	/// <param name="endRowIndex">Maximum row number to return.</param>
	protected override object IssueQuery(string strQuery, int startRowIndex, int endRowIndex)
	{
		StopProcessingRequestIfNotNeeded();
		if (m_error.IsFatal)
		{
			return null;
		}
		if (!string.IsNullOrEmpty(strQuery))
		{
			PortalContext context = PortalApplication.GetContext();
			QueryProvider queryProvider = new QueryProvider(context.SearchApplicationName);
			queryProvider.SetProperty("Maximum Rows", endRowIndex.ToString());
			try
			{
				if (Page.Request.UserLanguages != null && Page.Request.UserLanguages.Length > 0)
				{
					queryProvider.SetProperty("SQL Content Query Locale String", Page.Request.UserLanguages[0]);
				}
			}
			catch
			{
				queryProvider.SetProperty("SQL Content Query Locale String", m_si.SiteCulture.Name);
			}
			try
			{
				return queryProvider.Execute(strQuery, out m_strQueryServerName);
			}
			catch (UnauthorizedAccessException)
			{
				m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Fatal, GetLocResourceString(LocStringId.QueryBase_ErrorExecutingQueryAccessDenied_Text));
				return null;
			}
			catch (Exception ex2)
			{
				OleDbException ex3 = ex2 as OleDbException;
				if (ex3 != null && -2147215867 == ex3.ErrorCode)
				{
					m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Fatal, GetLocResourceString(LocStringId.QueryBase_ErrorExecutingQueryNoiseWord_Text));
				}
				else if (ex3 != null && -2147215314 == ex3.ErrorCode)
				{
					m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Fatal, GetLocResourceString(LocStringId.QueryBase_ErrorExecutingQueryCatlistIdChanged_Text));
				}
				else
				{
					if (ex3 != null && -2147217900 == ex3.ErrorCode)
					{
						DataSet dataSet = new DataSet();
						dataSet.Tables.Add(new DataTable());
						return dataSet;
					}
					m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Fatal, GetLocResourceString(LocStringId.QueryBase_ErrorExecutingQueryNoMachine_Text));
				}
				m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Info, ex2.ToString());
				m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Info, strQuery);
				return null;
			}
		}
		return null;
	}

	internal virtual string GenerateHtmlGroupTitle(DataRow objectDataRow, string strGroupByWhichColumnName, Microsoft.SharePoint.Portal.WebControls.GroupKeyInfo gki, int iGroupIndex)
	{
		if (!m_bNeedGroupBy)
		{
			return string.Empty;
		}
		string text = "<SPAN class=\"ms-smallheader\" tabindex=\"0\" alt=\"";
		string text2 = string.Empty;
		if (base.EnableGroupTypeInGroupbyTitle)
		{
			text2 = m_strCurrentGroupByKey + ": ";
		}
		text2 = ((!string.IsNullOrEmpty(gki.strGroupKey)) ? (text2 + gki.strGroupKey) : (text2 + base.TextForEmptyGroupTitle));
		text = text + HttpEncodingUtility.HtmlAttributeEncode(text2) + "\">";
		object dataRowColumnValue;
		if ("urn:schemas-microsoft-com:office:office#Author" == strGroupByWhichColumnName && GetLocResourceString(LocStringId.QueryBase_GroupByAuthorNoAuthor_Label) != gki.strGroupKey)
		{
			string text3 = text;
			text = text3 + "<a id=\"grpapvt_" + iGroupIndex.ToString(NumberFormatInfo.CurrentInfo) + "\" href=\"" + TargetPeoplePivotingPage + SPHttpUtility.UrlKeyValueEncode(gki.strGroupKey) + "&sr=1\">" + SPHttpUtility.HtmlEncode(text2) + "</a>";
		}
		else if ("urn:schemas.microsoft.com:fulltextqueryinfo:sitename" == strGroupByWhichColumnName && DataResultBase.m_csLocPeopleGroupTitle != gki.strGroupKey && IsResultTableContainsColumn("urn:schemas-microsoft-com:office:office#ows_SiteName") && (dataRowColumnValue = GetDataRowColumnValue(objectDataRow, "urn:schemas-microsoft-com:office:office#ows_SiteName")) != null && DBNull.Value != dataRowColumnValue && !string.IsNullOrEmpty(dataRowColumnValue.ToString()))
		{
			string text4 = text;
			text = text4 + "<a id=\"grpspvt_" + iGroupIndex.ToString(NumberFormatInfo.CurrentInfo) + "\" href=\"" + Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeTrustedAttributeValueUrl(text2) + "\">" + SPHttpUtility.HtmlEncode(dataRowColumnValue.ToString()) + "</a>";
			gki.strGroupDescription = dataRowColumnValue.ToString();
		}
		else
		{
			if ("urn:schemas-microsoft-com:publishing:Category" == strGroupByWhichColumnName)
			{
				throw new NotSupportedException();
			}
			text += SPHttpUtility.HtmlEncode(text2);
		}
		return text + "</SPAN>";
	}

	internal override void GenerateHtmlGroupFooter(Microsoft.SharePoint.Portal.WebControls.GroupRenderInfo gri, bool bExpaned, StringBuilder sbReturn)
	{
		string text = gri.index.ToString(NumberFormatInfo.CurrentInfo);
		string value = string.Empty;
		string value2 = string.Empty;
		if (IsIE5Plus && gri.cTotalNumberOfItems > gri.cTotalPreviewedItems)
		{
			string text2 = GenerateHtmlElementID("_te_" + text);
			string valueToEncode = base.ExpandGroupString.Replace("%1", (gri.cTotalNumberOfItems - gri.cTotalPreviewedItems).ToString(NumberFormatInfo.CurrentInfo)).Replace("%2", gri.gki.strGroupDescription);
			value = "<A class='ms-vb' id='" + text2 + "' style=\"" + (bExpaned ? "display:none" : string.Empty) + "\" href=\"javascript:" + m_strScriptNameOnToggleGroupMoreOrLess + "('" + text2 + "', '" + text + "',true)\">" + SPHttpUtility.HtmlEncode(valueToEncode) + "</A>";
			string text3 = GenerateHtmlElementID("_tc_" + text);
			string valueToEncode2 = base.CollapseGroupString.Replace("%1", (gri.cTotalNumberOfItems - gri.cTotalPreviewedItems).ToString(NumberFormatInfo.CurrentInfo)).Replace("%2", gri.gki.strGroupDescription);
			value2 = "<A class='ms-vb' id='" + text3 + "' style=\"" + (bExpaned ? string.Empty : "display:none") + "\" href=\"javascript:" + m_strScriptNameOnToggleGroupMoreOrLess + "('" + text3 + "', '" + text + "',false)\">" + SPHttpUtility.HtmlEncode(valueToEncode2) + "</A>";
		}
		string text4 = string.Empty;
		if (EnableGroupSeeFullListLink && m_bShowGroupSeeFullListLink && !string.IsNullOrEmpty(gri.gki.strGroupWhereMoreCondition))
		{
			string text5 = GenerateHtmlElementID("_sa_" + text);
			if (IsIE5Plus && (!string.IsNullOrEmpty(value) || !string.IsNullOrEmpty(value2)))
			{
				text4 = "<br />";
			}
			text4 = text4 + "<a id='" + text5 + "'";
			string valueToEncode3 = DataResultBase.m_csLocSeeFullListLabel.Replace("%1", gri.gki.strGroupDescription);
			string text6 = text4;
			text4 = text6 + " href=\"javascript:" + m_strScriptNameOnGroupFullListLink + "('" + base.ResultListID + "', '" + SPHttpUtility.HtmlEncode(SPHttpUtility.EcmaScriptStringLiteralEncode(gri.gki.strGroupWhereMoreCondition)).Replace("'", "&apos;") + "', '" + SPHttpUtility.HtmlEncode(SPHttpUtility.EcmaScriptStringLiteralEncode(gri.gki.strGroupDescription)).Replace("'", "&apos;") + "')\">" + SPHttpUtility.HtmlEncode(valueToEncode3) + "</a>";
		}
		if (!string.IsNullOrEmpty(value) || !string.IsNullOrEmpty(value2) || !string.IsNullOrEmpty(text4))
		{
			sbReturn.Append("<tr>");
			sbReturn.Append("<td style=\"padding-bottom:");
			sbReturn.Append(GetSpacing(Microsoft.SharePoint.Portal.WebControls.SpacingStyle.VBelowGroup));
			sbReturn.Append("\" colspan=\"");
			sbReturn.Append((base.ColSpanBeforeFirstColumn - 1).ToString(NumberFormatInfo.CurrentInfo));
			sbReturn.Append("\"></td>\r\n<td class=\"ms-pvtbicon\"></td>\r\n<td class=\"ms-pvtbbutton\" colspan=\"");
			sbReturn.Append((base.TotalColumnNumber - base.ColSpanBeforeFirstColumn + 1).ToString(NumberFormatInfo.CurrentInfo));
			sbReturn.Append("\">");
			if (IsIE5Plus)
			{
				sbReturn.Append(value);
				sbReturn.Append(value2);
			}
			if (!string.IsNullOrEmpty(text4))
			{
				sbReturn.Append(text4);
			}
			sbReturn.Append("</td></tr>\n");
		}
		else if (_GroupColumns > 1)
		{
			sbReturn.Append("<tr height='7px'><td></td></tr>");
		}
	}

	private void RetrievePeopleGroupKey(ref Microsoft.SharePoint.Portal.WebControls.GroupKeyInfo gki)
	{
		gki.strGroupKey = DataResultBase.m_csLocPeopleGroupTitle;
		gki.strGroupWhereMoreCondition = "\"DAV:contentclass\"='urn:content-class:SPSPeople'";
	}

	internal virtual Microsoft.SharePoint.Portal.WebControls.GroupKeyInfo[] GetResultRowGroupKey(DataRow objectDataRow, string strGroupByWhichColumnName)
	{
		Microsoft.SharePoint.Portal.WebControls.GroupKeyInfo[] array = new Microsoft.SharePoint.Portal.WebControls.GroupKeyInfo[1]
		{
			new Microsoft.SharePoint.Portal.WebControls.GroupKeyInfo()
		};
		string text = "\"" + strGroupByWhichColumnName + "\"";
		string csLocWhereIsVerb = DataResultBase.m_csLocWhereIsVerb;
		if (!IsResultTableContainsColumn(strGroupByWhichColumnName))
		{
			return array;
		}
		object dataRowColumnValue = GetDataRowColumnValue(objectDataRow, strGroupByWhichColumnName);
		switch (strGroupByWhichColumnName)
		{
		default:
			array = base.GetResultRowGroupKey(objectDataRow, strGroupByWhichColumnName);
			break;
		case "DAV:contentclass":
			if ("urn:content-class:SPSPeople" == m_strCurrentRowContentClass)
			{
				RetrievePeopleGroupKey(ref array[0]);
			}
			else
			{
				array = base.GetResultRowGroupKey(objectDataRow, strGroupByWhichColumnName);
			}
			if (string.IsNullOrEmpty(array[0].strGroupKey))
			{
				array[0].strGroupKey = DataResultBase.m_csLocDocumentGroupTypeTitle;
				array[0].strGroupDescription = DataResultBase.m_csLocSummaryWherePartText.Replace("%1", m_strCurrentGroupByKey).Replace("%2", csLocWhereIsVerb).Replace("%3", array[0].strGroupKey);
			}
			break;
		case "urn:schemas-microsoft-com:office:office#Author":
			array[0].strGroupWhereMoreCondition = text + "='" + array[0].strGroupKey.Replace("'", "''") + "'";
			if ("urn:content-class:SPSPeople" == m_strCurrentRowContentClass)
			{
				if (!IsResultTableContainsColumn("urn:schemas.microsoft.com:fulltextqueryinfo:displaytitle"))
				{
					return array;
				}
				dataRowColumnValue = GetDataRowColumnValue(objectDataRow, "urn:schemas.microsoft.com:fulltextqueryinfo:displaytitle");
			}
			if (dataRowColumnValue == null || DBNull.Value == dataRowColumnValue || string.IsNullOrEmpty(dataRowColumnValue.ToString()))
			{
				array[0].strGroupKey = GetLocResourceString(LocStringId.QueryBase_GroupByAuthorNoAuthor_Label);
				array[0].strGroupDescription = GetLocResourceString(LocStringId.QueryBase_SearchQuerySummaryNoAuthor_Text);
			}
			else
			{
				array[0].strGroupKey = dataRowColumnValue.ToString();
				array[0].strGroupDescription = GetLocResourceString(LocStringId.QueryBase_SearchQuerySummaryByAuthor_Text).Replace("%1", array[0].strGroupKey);
			}
			break;
		case "urn:schemas.microsoft.com:fulltextqueryinfo:sitename":
			if ("urn:content-class:SPSPeople" == m_strCurrentRowContentClass)
			{
				RetrievePeopleGroupKey(ref array[0]);
			}
			else if (dataRowColumnValue == null || DBNull.Value == dataRowColumnValue || string.IsNullOrEmpty(dataRowColumnValue.ToString()))
			{
				array[0].strGroupKey = GetLocResourceString(LocStringId.QueryBase_GroupBySiteNoSite_Label);
			}
			else
			{
				array[0].strGroupKey = dataRowColumnValue.ToString();
				array[0].strGroupWhereMoreCondition = text + "='" + array[0].strGroupKey.Replace("'", "''") + "'";
			}
			array[0].strGroupDescription = GetLocResourceString(LocStringId.QueryBase_SearchQuerySummaryBySite_Text).Replace("%1", array[0].strGroupKey);
			break;
		case "DAV:getlastmodified":
		case "CreationDate":
			if ("urn:content-class:SPSPeople" == m_strCurrentRowContentClass)
			{
				RetrievePeopleGroupKey(ref array[0]);
			}
			else
			{
				array = GetResultRowGroupKeyForDate(objectDataRow, strGroupByWhichColumnName);
			}
			break;
		case "DAV:getcontentlength":
			if ("urn:content-class:SPSPeople" == m_strCurrentRowContentClass)
			{
				RetrievePeopleGroupKey(ref array[0]);
			}
			else
			{
				array = GetResultRowGroupKeyForSize(objectDataRow, strGroupByWhichColumnName);
			}
			break;
		case "urn:schemas.microsoft.com:fulltextqueryinfo:rank":
			if (IsBestBet(objectDataRow))
			{
				array[0].strGroupKey = GetLocResourceString(LocStringId.QueryBase_GroupByRankBestBetsTitle_Label);
			}
			else
			{
				array[0].strGroupKey = GetLocResourceString(LocStringId.QueryBase_GroupByRankNonBestBetsTitle_Label);
			}
			break;
		case "urn:schemas-microsoft-com:publishing:Category":
			if ("urn:content-class:SPSPeople" == m_strCurrentRowContentClass)
			{
				RetrievePeopleGroupKey(ref array[0]);
			}
			else
			{
				array = GetResultRowGroupKeyForCategory(objectDataRow, strGroupByWhichColumnName);
			}
			break;
		}
		return array;
	}

	/// <summary>The IsBestBet method of the QueryResultBase class gets a flag that indicates whether the specified search result is a Best Bet.</summary>
	/// <returns>A Boolean value; true if the specified search result is a Best Bet; otherwise, false.</returns>
	/// <param name="objectDataRow">DataRow that represents one result in the result set.</param>
	protected virtual bool IsBestBet(DataRow objectDataRow)
	{
		object obj = (IsResultTableContainsColumn("urn:schemas.microsoft.com:fulltextqueryinfo:rank") ? GetDataRowColumnValue(objectDataRow, "urn:schemas.microsoft.com:fulltextqueryinfo:rank") : null);
		if (obj != null && DBNull.Value != obj && !string.IsNullOrEmpty(m_strKeywords))
		{
			int num;
			try
			{
				num = Convert.ToInt32(obj.ToString(), NumberFormatInfo.CurrentInfo);
			}
			catch
			{
				return false;
			}
			return num > 900;
		}
		return false;
	}

	internal void ComposeSimplifiedSearchSummary()
	{
		if (m_error.IsFatal || string.IsNullOrEmpty(m_strQueryInputs) || !(m_strQueryInputs != "None"))
		{
			return;
		}
		Hashtable hashtable = Microsoft.SharePoint.Portal.WebControls.SearchCommon.SplitDecodeUrlParamString(m_strQueryInputs);
		if (hashtable.Contains("db"))
		{
			m_strSpecialSearchSummary = string.Format(CultureInfo.CurrentCulture, GetLocResourceString(LocStringId.QueryBase_SearchQuerySummaryForDocumentsBy_Text), new object[1] { hashtable["db"].ToString() });
			m_strSimplifiedSearchSummary = GetLocResourceString(LocStringId.QueryBase_SearchQuerySimpleSummaryDocumentsBy_Text).Replace("%1", hashtable["db"].ToString());
			return;
		}
		if (hashtable.Contains("k"))
		{
			m_strKeywords = hashtable["k"].ToString();
		}
		else
		{
			m_strKeywords = string.Empty;
		}
		if (!string.IsNullOrEmpty(m_strKeywords))
		{
			if (!string.IsNullOrEmpty(m_strContextSensitiveScopeRealName))
			{
				m_strSpecialSearchSummary = string.Format(CultureInfo.CurrentCulture, GetLocResourceString(LocStringId.QueryBase_SearchQuerySummaryForContextSensitiveScope_Text), new object[1] { m_strContextSensitiveScopeRealName });
				m_strSimplifiedSearchSummary = string.Format(CultureInfo.CurrentCulture, GetLocResourceString(LocStringId.SearchResult_PinToSearchTitleWithScope_Text), new object[2] { m_strKeywords, m_strContextSensitiveScopeRealName });
			}
			else
			{
				m_strSimplifiedSearchSummary = string.Format(CultureInfo.CurrentCulture, GetLocResourceString(LocStringId.SearchResult_PinToSearchTitle_Text), new object[1] { m_strKeywords });
			}
		}
		else
		{
			m_strSimplifiedSearchSummary = GetLocResourceString(LocStringId.QueryBase_SearchQuerySimpleSummaryPropertyOnly_Text);
		}
	}

	internal override Control CreateToolBarButtonForSubscribeControl()
	{
		return null;
	}

	internal virtual void GenerateHtmlForUrlAndSize(StringBuilder sbRenderRowHtml, DataRow objectDataRow, string strElemIDPrefix)
	{
		if (m_strCurrentRowUrl == null || m_strCurrentRowUrl.Trim().Length == 0)
		{
			return;
		}
		string text = string.Empty;
		string attributeToEncode = strElemIDPrefix + "_u";
		if (IsResultTableContainsColumn("DAV:getcontentlength"))
		{
			object dataRowColumnValue = GetDataRowColumnValue(objectDataRow, "DAV:getcontentlength");
			try
			{
				long iSize = Convert.ToInt64(dataRowColumnValue.ToString(), NumberFormatInfo.CurrentInfo);
				text = Microsoft.SharePoint.Portal.WebControls.SearchCommon.FormatFileSize(iSize);
			}
			catch
			{
			}
			if (!string.IsNullOrEmpty(text))
			{
				text = m_strHrefSizeSeparator + text;
			}
		}
		sbRenderRowHtml.Append(base.HtmlTableCellBeforeFirstColumn);
		sbRenderRowHtml.Append("<td colspan=\"");
		sbRenderRowHtml.Append((base.TotalColumnNumber - base.ColSpanBeforeFirstColumn).ToString(NumberFormatInfo.CurrentInfo));
		sbRenderRowHtml.Append("\" style=\"padding-left:");
		sbRenderRowHtml.Append(GetSpacing(Microsoft.SharePoint.Portal.WebControls.SpacingStyle.FirstColumnPaddingLeft));
		sbRenderRowHtml.Append("\" class=\"ms-srchUrl\">\n<A id=\"");
		sbRenderRowHtml.Append(HttpEncodingUtility.HtmlAttributeEncode(attributeToEncode));
		sbRenderRowHtml.Append("\" href=\"");
		sbRenderRowHtml.Append(m_strCurrentRowUrlForAttributeValueUrl);
		sbRenderRowHtml.Append("\">");
		string text2 = m_strCurrentRowUrl;
		int num = text2.IndexOf('?');
		if (num > 0 && (m_strCurrentRowContentClass == "urn:content-class:SPSPeople" || m_strCurrentRowContentClass == "urn:content-classes:SPSCategory" || m_strCurrentRowContentClass == "STS_Web" || m_strCurrentRowContentClass.IndexOf("STS_List") == 0))
		{
			text2 = text2.Substring(0, num);
		}
		sbRenderRowHtml.Append(SPHttpUtility.HtmlEncode(text2));
		sbRenderRowHtml.Append("</A> ");
		sbRenderRowHtml.Append(SPHttpUtility.HtmlEncode(text));
		sbRenderRowHtml.Append("</td><td></td>\n");
	}

	internal virtual string GenerateHtmlForActionsLinks(DataRow objectDataRow, string strElemIDPrefix)
	{
		StringBuilder stringBuilder = AcquireStringBuilder(256);
		string text = string.Empty;
		string attributeToEncode = strElemIDPrefix + "_p";
		_ = strElemIDPrefix + "_t";
		try
		{
			text = QuickLinkCreator.GetClientLink(objectDataRow["urn:schemas-microsoft-com:sharepoint:portal:objectid"], objectDataRow["urn:schemas.microsoft.com:fulltextqueryinfo:displaytitle"].ToString(), m_strCurrentRowUrlForClientGet, m_strCurrentRowContentClass, "GetPinLink('" + base.ResultListID + "')");
			if (!string.IsNullOrEmpty(text))
			{
				stringBuilder.Append("<A id=\"");
				stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(attributeToEncode));
				stringBuilder.Append("\" href=\"");
				stringBuilder.Append(Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeTrustedAttributeValueUrl(text));
				stringBuilder.Append("\">");
				if (m_strCurrentRowContentClass == "urn:content-class:SPSPeople")
				{
					stringBuilder.Append(DataResultBase.m_csEncodedLocAddToContactLinksLabel);
				}
				else
				{
					stringBuilder.Append(DataResultBase.m_csEncodedLocAddToQuickLinksLabel);
				}
				stringBuilder.Append("</A>");
			}
		}
		catch (Exception ex)
		{
			m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Warning, " stack: " + ex.Message.ToString());
		}
		string attributeToEncode2 = strElemIDPrefix + "_mi";
		if ("urn:content-class:SPSPeople" != m_strCurrentRowContentClass && "urn:content-classes:SPSCategory" != m_strCurrentRowContentClass)
		{
			if (!string.IsNullOrEmpty(text))
			{
				stringBuilder.Append(" | ");
			}
			stringBuilder.Append("<A id=\"");
			stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(attributeToEncode2));
			stringBuilder.Append("\" href=\"");
			if (Microsoft.SharePoint.Portal.WebControls.SearchCommon.IsContentClassListing(m_strCurrentRowContentClass))
			{
				stringBuilder.Append(Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeAttributeValueUrlInSearch(m_strCurrentRowCrawledUrl, base.ShouldFullCheckUrl));
			}
			else
			{
				string text2 = objectDataRow["urn:schemas-microsoft-com:office:office#Author"].ToString();
				string value = string.Empty;
				if (!string.IsNullOrEmpty(text2))
				{
					value = "&p=" + SPHttpUtility.UrlKeyValueEncode(text2);
				}
				string value2 = string.Empty;
				if (m_strKeywords != null && m_strKeywords.Trim().Length > 0)
				{
					value2 = "&k=" + SPHttpUtility.UrlKeyValueEncode(m_strKeywords);
				}
				stringBuilder.Append("/moreinfo.aspx?url=");
				stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(m_strCurrentRowCrawledUrl));
				stringBuilder.Append(value);
				stringBuilder.Append(value2);
			}
			stringBuilder.Append("\">");
			stringBuilder.Append(DataResultBase.m_csEncodedLocMoreInfoLabel);
			stringBuilder.Append("</A>");
		}
		string result = stringBuilder.ToString();
		ReleaseStringBuilder(stringBuilder);
		return result;
	}

	internal override void RegisterClientScriptHiddenControls()
	{
		if (SupportSubscribe)
		{
			_ = HasSubscribeRight;
		}
		Page.ClientScript.RegisterHiddenField(m_strWhereMoreConditionHiddenCtrlName, "None");
		Page.ClientScript.RegisterHiddenField(m_strWhereMoreDescriptionHiddenCtrlName, "None");
		Page.ClientScript.RegisterHiddenField(m_strQueryInputsHiddenCtrlName, m_strQueryInputs);
		Page.ClientScript.RegisterHiddenField(m_strBlockSeeFullListGroupByValueHiddenCtrlName, m_strBlockSeeFullListGroupByValue);
		QuickLinkCreator.Initialize(Page);
		base.RegisterClientScriptHiddenControls();
	}

	internal override void WriteClientScriptHiddenControls(StringBuilder sbReturn)
	{
		sbReturn.Append("<input type=\"hidden\" name=\"");
		sbReturn.Append(m_strSavedQueryPartHiddenCtrlName);
		sbReturn.Append("\" value=\"");
		sbReturn.Append(HttpEncodingUtility.HtmlAttributeEncode(m_strSavedQueryPart));
		sbReturn.Append("\" />");
		base.WriteClientScriptHiddenControls(sbReturn);
	}

	/// <summary>Override the GetQueryResults method of the QueryResultBase class if your derived class needs to support asynchronous queries.</summary>
	/// <returns>Object that contains the results for the specified query. You can cast this object as a DataSet.</returns>
	/// <param name="queryHandle">Object that contains the unique identifier for a query.</param>
	protected override object GetQueryResults(object queryHandle)
	{
		return queryHandle;
	}

	internal DataSet GetQueryResults()
	{
		return (DataSet)GetQueryResults(m_objQueryHandle);
	}

	/// <summary>The OnPreRender method of the QueryResultBase class overrides the Microsoft.SharePoint.WebPartPages.WebPart.OnPreRender method. This method raises the System.Web.UI.Control.PreRender event that occurs immediately before the Web Part is rendered to its containing Web Part Page.</summary>
	/// <param name="sender">The sender of the event.</param>
	/// <param name="e">A System.EventArgs object that contains the event data</param>
	protected override void OnPreRender(object sender, EventArgs e)
	{
		StopProcessingRequestIfNotNeeded();
		if (!OutOfContext && (!base.OnlyShowUpUnderPortalSite || base.UnderPortalSite) && !TemplateMode)
		{
			try
			{
				ComposeSimplifiedSearchSummary();
			}
			catch (Exception ex)
			{
				m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Info, ex.ToString());
			}
			CreateCustomMenu();
			base.OnPreRender(sender, e);
		}
	}

	/// <summary>The RenderWebPart method of the QueryResultBase class overrides the Microsoft.SharePoint.WebPartPages.WebPart.RenderWebPart method. This method renders the HTML for the body of this Web Part to the client.</summary>
	/// <param name="writer">The HtmlTextWriter object that receives the WebPart content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		if (OutOfContext)
		{
			RenderOutOfContextMode(writer);
		}
		else
		{
			if (TemplateMode)
			{
				return;
			}
			if (base.OnlyShowUpUnderPortalSite && !base.UnderPortalSite)
			{
				RenderOutOfContextMode(writer);
				return;
			}
			base.RenderWebPart(writer);
			if (!base.EnableQueryLogging && !base.EnableSQLCommandLogging)
			{
				return;
			}
			try
			{
				if (base.EnableQueryLogging)
				{
					Page.Response.AppendToLog(" [Microsoft Office SharePoint Portal Server 2003 LOG]:  Terms: " + SPHttpUtility.UrlKeyValueEncode(m_strKeywords) + " Search Server Name : " + SPHttpUtility.UrlKeyValueEncode(m_strQueryServerName) + " " + ((!string.IsNullOrEmpty(m_strSearchScopes)) ? (" Scope: " + m_strSearchScopes) : string.Empty) + ((!string.IsNullOrEmpty(m_strSearchByType)) ? (" Type: " + m_strSearchByType) : " "));
				}
				if (base.EnableSQLCommandLogging)
				{
					Page.Response.AppendToLog(" [Microsoft Office SharePoint Portal Server 2003 SQL QUERY LOG]: " + SPHttpUtility.UrlKeyValueEncode(m_strQueryIssued.Replace("\r", " ").Replace("\n", " ") + " "));
				}
			}
			catch (Exception)
			{
			}
		}
	}

	internal virtual void RenderQueryTime(StringBuilder sbReturn)
	{
		if (SupportQueryTime)
		{
			string locResourceString = GetLocResourceString(LocStringId.QueryBase_SearchQueryTime_Text);
			if (locResourceString != null)
			{
				sbReturn.Append(SPHttpUtility.HtmlEncode(locResourceString.Replace("%1", m_queryDuration.TotalSeconds.ToString("F2", (NumberFormatInfo)m_si.SiteUICulture.GetFormat(typeof(NumberFormatInfo))))));
			}
		}
	}

	internal string GetMoreInfoLink(DataRow objectDataRow, string strHref)
	{
		if (Microsoft.SharePoint.Portal.WebControls.SearchCommon.IsContentClassListing(m_strCurrentRowContentClass))
		{
			return m_strCurrentRowCrawledUrl;
		}
		string text = string.Empty;
		if (IsResultTableContainsColumn("urn:schemas-microsoft-com:office:office#Author"))
		{
			object dataRowColumnValue = GetDataRowColumnValue(objectDataRow, "urn:schemas-microsoft-com:office:office#Author");
			if (dataRowColumnValue != null && DBNull.Value != dataRowColumnValue && !string.IsNullOrEmpty(dataRowColumnValue.ToString()))
			{
				text = "&p=" + SPHttpUtility.UrlKeyValueEncode(dataRowColumnValue.ToString());
			}
		}
		return "/moreinfo.aspx?url=" + SPHttpUtility.UrlKeyValueEncode(strHref) + text;
	}

	internal virtual DataTable GetQueryResultsDataTable()
	{
		if (3 == base.ReturnedDataType)
		{
			m_rgDRQueryResult = m_objQueryResults as ArrayList;
			if (m_rgDRQueryResult == null || m_rgDRQueryResult.Count == 0)
			{
				return null;
			}
			return ((DataRow)m_rgDRQueryResult[0]).Table;
		}
		if (!(m_objQueryResults is DataSet dataSet))
		{
			return null;
		}
		return dataSet.Tables[0];
	}

	internal override object GetQueryResultsDataTable(object objQueryResults)
	{
		m_dtQueryResult = GetQueryResultsDataTable();
		return m_dtQueryResult;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		if (_DesignTimeUseNoResults)
		{
			return "<table>\r\n\t\t\t\t\t<tr><td class=\"ms-descriptiontext\">\r\n\t\t\t\t\t" + GetDisplayHtmlForNoResults() + "\r\n\t\t\t\t</td></tr>\r\n\t\t\t\t</table>";
		}
		return "<div class=\"ms-vb\">" + DesignTimeHtml + "</div>";
	}

	internal override void SetCurrentRow(int iRowID)
	{
	}

	/// <summary>Override the GetCurrentRow method of the QueryResultBase class to get the current row in the search result set.</summary>
	/// <returns>Object that represents the current row in the result set. Default value is null.</returns>
	protected override object GetCurrentRow()
	{
		return null;
	}

	internal override object GetRow(int iRowID)
	{
		if (3 == base.ReturnedDataType)
		{
			return m_rgDRQueryResult[iRowID];
		}
		return m_dtQueryResult.Rows[iRowID];
	}

	/// <summary>The GetTotalResultRowNumber method of the QueryResultBase class gets the total number of rows in the result set.</summary>
	/// <returns>An Int32 that equals the total number of rows in the result DataSet.</returns>
	protected override int GetTotalResultRowNumber()
	{
		if (3 == base.ReturnedDataType)
		{
			if (m_rgDRQueryResult == null)
			{
				return 0;
			}
			if (m_bSupportTrimMatchingItemsToStart)
			{
				return m_rgDRQueryResult.Count;
			}
			return m_rgDRQueryResult.Count - m_startRowsOfCurrentPage;
		}
		if (m_dtQueryResult == null)
		{
			return 0;
		}
		if (m_bSupportTrimMatchingItemsToStart)
		{
			return m_dtQueryResult.Rows.Count;
		}
		return m_dtQueryResult.Rows.Count - m_startRowsOfCurrentPage;
	}

	internal override object GetDataRowColumnValue(object objectDataRow, object objColumnURI)
	{
		DataRow dataRow = objectDataRow as DataRow;
		return dataRow[objColumnURI.ToString()];
	}

	internal override object GetDataRowColumnValue(int iRowIDInResultTable, object objColumnURI)
	{
		if (3 == base.ReturnedDataType)
		{
			return ((DataRow)m_rgDRQueryResult[iRowIDInResultTable])[objColumnURI.ToString()];
		}
		return m_dtQueryResult.Rows[iRowIDInResultTable][objColumnURI.ToString()];
	}

	internal override object GetDataRowColumnValue(int iRowIDInResultTable, int iColumnID)
	{
		return null;
	}

	internal override object GetCurrentDataRowColumnValue(object objColumnURI)
	{
		return null;
	}

	internal override object GetCurrentDataRowColumnValue(int iColumnID)
	{
		return null;
	}

	internal override string GenerateHtmlGroupTitle(object objectDataRow, string strGroupByWhichColumnName, Microsoft.SharePoint.Portal.WebControls.GroupKeyInfo gki, int iGroupIndex)
	{
		DataRow objectDataRow2 = objectDataRow as DataRow;
		return GenerateHtmlGroupTitle(objectDataRow2, strGroupByWhichColumnName, gki, iGroupIndex);
	}

	internal override Microsoft.SharePoint.Portal.WebControls.GroupKeyInfo[] GetResultRowGroupKey(object objectDataRow, string strGroupByWhichColumnName)
	{
		DataRow objectDataRow2 = objectDataRow as DataRow;
		return GetResultRowGroupKey(objectDataRow2, strGroupByWhichColumnName);
	}

	internal override string GenerateHtmlForItemIcon(object objectDataRow, int iIndexOfItemInDataSet, int iIndexOfItemInGroup, string strElemIDPrefix)
	{
		DataRow objectDataRow2 = objectDataRow as DataRow;
		return GenerateHtmlForItemIcon(objectDataRow2, iIndexOfItemInDataSet, iIndexOfItemInGroup, strElemIDPrefix);
	}

	/// <summary>The GenerateHtmlForItemIcon method of the QueryResultBase class generates the HTML for the icon for the specified DataRow in the search result set.</summary>
	/// <returns>String that contains HTML for the icon to be displayed for each matching item.</returns>
	/// <param name="objectDataRow">DataRow that represents a single item.</param>
	/// <param name="iIndexOfItemInDataSet">Index of row in the result DataSet.</param>
	/// <param name="iIndexOfItemInGroup">Index of an item in a group when grouping is enabled. This index is used to expand and collapse groups of results.</param>
	/// <param name="strElemIDPrefix">This element is used for HTML automation and is reserved for internal use only.</param>
	protected virtual string GenerateHtmlForItemIcon(DataRow objectDataRow, int iIndexOfItemInDataSet, int iIndexOfItemInGroup, string strElemIDPrefix)
	{
		return base.GenerateHtmlForItemIcon(objectDataRow, iIndexOfItemInDataSet, iIndexOfItemInGroup, strElemIDPrefix);
	}

	/// <summary>The GenerateHtmlForRowColumn method of the QueryResultBase class generates the HTML that is displayed for a table cell in a table row for the specified DataRow in the search result set. This position in the rendered HTML results contains the path to the specified item.</summary>
	/// <param name="objectDataRow">Reference to the DataRow in the result set.</param>
	/// <param name="strColumnHtml">StringBuilder that contains the HTML for the specified column. HTML is appended to this string.</param>
	/// <param name="iColumn">Index of the column to modify.</param>
	protected virtual void GenerateHtmlForRowColumn(DataRow objectDataRow, StringBuilder strColumnHtml, int iColumn)
	{
		base.GenerateHtmlForRowColumn(objectDataRow, strColumnHtml, iColumn);
	}

	internal override void GenerateHtmlForRowColumn(object objectDataRow, StringBuilder strColumnHtml, int iColumn)
	{
		DataRow objectDataRow2 = objectDataRow as DataRow;
		GenerateHtmlForRowColumn(objectDataRow2, strColumnHtml, iColumn);
	}

	internal virtual string GenerateHtmlControlsBeforeIcon(DataRow objectDataRow, int iIndexOfItemInGroup)
	{
		return base.GenerateHtmlControlsBeforeIcon(objectDataRow, iIndexOfItemInGroup);
	}

	internal override string GenerateHtmlControlsBeforeIcon(object objectDataRow, int iIndexOfItemInGroup)
	{
		DataRow objectDataRow2 = objectDataRow as DataRow;
		return GenerateHtmlControlsBeforeIcon(objectDataRow2, iIndexOfItemInGroup);
	}

	/// <summary>The GenerateHtmlOneRowForOneItem method of the QueryResultBase class generates the HTML for one row for the specified DataRow in the search result set.</summary>
	/// <param name="objectDataRow">DataRow that represents the item in the result set.</param>
	/// <param name="sbRenderRowHtml">StringBuilder that contains the HTML for the specified row.</param>
	/// <param name="rowID">Index of the row of data to generate. 0 indicates that the first HTML table row.</param>
	/// <param name="strStyleClass">Style from the stylesheet that applies to this row. This parameter is reserved for internal use.</param>
	/// <param name="iIndexOfItemInDataSet">Index of this item in the result set to render. 0 represents the first item.</param>
	/// <param name="iIndexOfItemInGroup">Index of this item in its group. This value is used to expand and collapse the result group in the browser.</param>
	protected virtual void GenerateHtmlOneRowForOneItem(DataRow objectDataRow, StringBuilder sbRenderRowHtml, int rowID, string strStyleClass, int iIndexOfItemInDataSet, int iIndexOfItemInGroup)
	{
		base.GenerateHtmlOneRowForOneItem(objectDataRow, sbRenderRowHtml, rowID, strStyleClass, iIndexOfItemInDataSet, iIndexOfItemInGroup);
	}

	internal override void GenerateHtmlOneRowForOneItem(object objectDataRow, StringBuilder sbRenderRowHtml, int rowID, string strStyleClass, int iIndexOfItemInDataSet, int iIndexOfItemInGroup)
	{
		DataRow objectDataRow2 = objectDataRow as DataRow;
		GenerateHtmlOneRowForOneItem(objectDataRow2, sbRenderRowHtml, rowID, strStyleClass, iIndexOfItemInDataSet, iIndexOfItemInGroup);
	}

	/// <summary>The GenerateMenuButtonHtmlForItem method of the QueryResultBase class generates HTML for the menu button.</summary>
	/// <returns>String that contains the HTML string to render the button.</returns>
	/// <param name="objectDataRow">DataRow that represents the current item.</param>
	/// <param name="iRow">Index of the DataRow in the DataSet.</param>
	/// <param name="strHtmlInECB">HTML to be displayed in the menu button. This HTML is displayed for the menu button regardless of whether the mouse is hovered over the button.</param>
	protected virtual string GenerateMenuButtonHtmlForItem(DataRow objectDataRow, int iRow, string strHtmlInECB)
	{
		return base.GenerateMenuButtonHtmlForItem(objectDataRow, iRow, strHtmlInECB);
	}

	internal override string GenerateMenuButtonHtmlForItem(object objectDataRow, int iRow, string strHtmlInECB)
	{
		DataRow objectDataRow2 = objectDataRow as DataRow;
		return GenerateMenuButtonHtmlForItem(objectDataRow2, iRow, strHtmlInECB);
	}

	/// <summary>The GetItemUrl method of the QueryResultBase class gets the URL of the specifed DataRow that represents one item in the result set.</summary>
	/// <returns>String that contains the URL of the item specified in the objectDataRow parameter.</returns>
	/// <param name="objectDataRow">DataRow that represents one item in the result set.</param>
	protected virtual string GetItemUrl(DataRow objectDataRow)
	{
		return base.GetItemUrl(objectDataRow);
	}

	internal override string GetItemUrl(object objectDataRow)
	{
		DataRow objectDataRow2 = objectDataRow as DataRow;
		return GetItemUrl(objectDataRow2);
	}

	internal virtual string GetItemIconUrl(DataRow objectDataRow, string strContentclass, string strFileName, int iPixelSize, out string strDescription)
	{
		return Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetItemIconUrl(Page.Cache, objectDataRow, strContentclass, strFileName, iPixelSize, out strDescription);
	}

	internal override string GetItemIconUrl(object objectDataRow, string strContentclass, string strFileName, int iPixelSize, out string strDescription)
	{
		DataRow objectDataRow2 = objectDataRow as DataRow;
		return GetItemIconUrl(objectDataRow2, strContentclass, strFileName, iPixelSize, out strDescription);
	}

	internal override void SetDataColumnSchema(object objSchema)
	{
	}

	internal void GetResultRange(out int iPageNumber, out int cTotal)
	{
		if (m_dtQueryResult == null)
		{
			iPageNumber = (cTotal = -1);
			return;
		}
		iPageNumber = m_curPageNumber;
		cTotal = GetTotalResultRowNumber();
	}
}

using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Xml.Serialization;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.Search;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>Implements the search results Web Part on the Microsoft Office SharePoint Portal Server 2003 search page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Designer("Microsoft.SharePoint.Portal.WebControls.Designer.QueryResultsDesigner")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:portal:SearchResults")]
public class SearchResults : QueryResultBase
{
	private string m_strViewType;

	private StringBuilder m_strResizePeoplePics = new StringBuilder(256);

	private static string m_AboutMeURI = "urn:schemas.microsoft.com:fulltextqueryinfo:description";

	private QueryResultsDateTimeFormatType _DateTimeFormatType;

	/// <summary>Gets or sets the display format for the date and time.</summary>
	/// <returns>Member of the Microsoft.SharePoint.Portal.WebControls.QueryResultsDateTimeFormatType enumeration that determines the display format for the date and time.</returns>
	[DefaultValue(QueryResultsDateTimeFormatType.Standard)]
	[Resources("SearchResults_DataTimeFormat_PropertyName", "Webpart__Custome_Property_Text", "SearchResults_DataTimeFormat_PropertyDescription")]
	[WebPartStorage(Storage.Shared)]
	public QueryResultsDateTimeFormatType SearchResultDateTimeFormat
	{
		get
		{
			return _DateTimeFormatType;
		}
		set
		{
			_DateTimeFormatType = value;
		}
	}

	internal string DateTimeFormatString
	{
		get
		{
			if (SearchResultDateTimeFormat == QueryResultsDateTimeFormatType.Standard)
			{
				return "d";
			}
			return GetLocResourceString(LocStringId.SearchResults_CustomizeDataTimeFormat_FormatString);
		}
	}

	/// <summary>Initializes a new instance of the SearchResults class.</summary>
	public SearchResults()
	{
		base.SortByList = "%__resource(QueryBase_SortByRelevance_Label)__%, urn:schemas.microsoft.com:fulltextqueryinfo:rank DESC;\r\n%__resource(QueryBase_SortByDate_Label)__%, DAV:getlastmodified DESC;\r\n%__resource(QueryBase_SortByAuthorContact_Label)__%, urn:schemas-microsoft-com:office:office#Author;\r\n%__resource(QueryBase_SortByTitle_Label)__%, urn:schemas.microsoft.com:fulltextqueryinfo:displaytitle;\r\n%__resource(QueryBase_SortBySize_Label)__%, DAV:getcontentlength;\r\n";
		base.GroupByList = "%__resource(QueryBase_GroupBySite_Label)__%, urn:schemas.microsoft.com:fulltextqueryinfo:sitename;\r\n%__resource(QueryBase_GroupByDate_Label)__%, DAV:getlastmodified;\r\n%__resource(QueryBase_GroupByAuthor_Label)__%, urn:schemas-microsoft-com:office:office#Author;\r\n%__resource(QueryBase_GroupBySize_Label)__%, DAV:getcontentlength;\r\n%__resource(QuickLinks_Type_Category_Text)__%, urn:schemas-microsoft-com:publishing:Category;\r\n%__resource(LogResults_GroupByNone_Label)__%,;\r\n";
		base.ColumnURIs = "urn:schemas.microsoft.com:fulltextqueryinfo:displaytitle;\r\nurn:schemas-microsoft-com:office:office#Author;\r\nDAV:getlastmodified DESC;\r\n";
		base.ColumnWidths = "300px;168px;105px";
		base.OpenNewWindowForMatchingItems = false;
		base.OnlyShowUpUnderPortalSite = true;
		base.ShouldFullCheckUrl = false;
		base.LastColumnAlign = SiteInfo.GetRightAlignValue();
		ShouldReSortGroupBeforeRender = true;
		base.ShowRankForEachItem = false;
		base.MaxMatchingItemsNumber = 40;
		base.BufMinAllocSize = 6000;
		base.BufAllocForEachItem = 2100;
		RowNumberForEachItem = 5;
		base.ColumnNumberForEachItem = 3;
		base.HasOwnQueryContext = false;
		base.RenderRowSeparatorAfterTheGroupTitle = true;
		base.GetHrefOnClient = true;
		base.SpacingStyleSheetID = 11;
		UseHugeStringBuilderBuffer = true;
		base.QueryTemplateSelectPart = "SELECT\r\n\"DAV:href\",\r\n\"DAV:displayname\",\r\n\"DAV:contentclass\",\r\n\"DAV:getlastmodified\",\r\n\"DAV:getcontentlength\",\r\n\"DAV:iscollection\",\r\n\"urn:schemas-microsoft-com:sharepoint:portal:profile:WorkPhone\",\r\n\"urn:schemas-microsoft-com:sharepoint:portal:profile:WorkEmail\",\r\n\"urn:schemas-microsoft-com:sharepoint:portal:profile:Title\",\r\n\"urn:schemas-microsoft-com:sharepoint:portal:profile:Department\",\r\n\"urn:schemas.microsoft.com:fulltextqueryinfo:PictureURL\",\r\n\"urn:schemas-microsoft-com:office:office#Author\",\r\n\"urn:schemas.microsoft.com:fulltextqueryinfo:description\",\r\n\"urn:schemas.microsoft.com:fulltextqueryinfo:rank\",\r\n\"urn:schemas.microsoft.com:fulltextqueryinfo:sitename\",\r\n\"urn:schemas.microsoft.com:fulltextqueryinfo:displaytitle\",\r\n\"urn:schemas-microsoft-com:publishing:Category\",\r\n\"urn:schemas-microsoft-com:office:office#ows_CrawlType\",\r\n\"urn:schemas-microsoft-com:office:office#ows_ListTemplate\",\r\n\"urn:schemas-microsoft-com:office:office#ows_SiteName\",\r\n\"urn:schemas-microsoft-com:office:office#ows_ImageWidth\",\r\n\"urn:schemas-microsoft-com:office:office#ows_ImageHeight\",\r\n\"DAV:getcontenttype\",\r\n\"urn:schemas-microsoft-com:sharepoint:portal:area:Path\",\r\n\"urn:schemas-microsoft-com:sharepoint:portal:area:CategoryUrlNavigation\",\r\n\"urn:schemas-microsoft-com:publishing:CategoryTitle\",\r\n\"urn:schemas.microsoft.com:sharepoint:portal:isdocument\",\r\n\"urn:schemas.microsoft.com:fulltextqueryinfo:sdid\",\r\n\"urn:schemas-microsoft-com:sharepoint:portal:objectid\"\r\n";
		base.QueryTemplateFromPart = " %__scopecatalogs__%";
		base.QueryTemplateWherePart = "where " + SearchQueryCreator.FreeTextPropertyWeights + "\r\n((\"urn:schemas-microsoft-com:publishing:HomeBestBetKeywords\"= some array ['%__keywordinputnoboundaryquote__%'] RANK BY COERCION(absolute, 999))\r\nOR (FREETEXT(\"urn:schemas-microsoft-com:sharepoint:portal:profile:PreferredName\", '%__keywordinput__%') RANK BY COERCION(multiply, 0.01))\r\nOR FREETEXT(#WeightedProps, '%__keywordinput__%') )\r\nAND (%__sourcegroups__%) %__morewhereCondition__%\r\n";
		base.QueryTemplateOrderByPart = " ORDER BY %__sort_by__%";
		base.EnableGroupSeeFullListLink = false;
		base.IncludeManagementControls = true;
		base.AdvancedPagingControlMode = 3;
		base.RemoveDuplicateUrls = true;
		base.EnableSmartGrouping = true;
		base.SupportActionsMenu = false;
		base.SupportGroupIcon = false;
		base.SupportExpandCollapseAll = true;
		SupportRowSeparator = false;
		base.EnableGroupTypeInGroupbyTitle = false;
		base.EnableQueryLogging = true;
		base.FirstColumnStyleClassWhenNoSeparator = "ms-srchTitle";
		base.DefaultSortBy = "\"urn:schemas.microsoft.com:fulltextqueryinfo:rank\" DESC";
		base.LocIdForNoResults = LocStringId.SearchResult_WarningNoMatchingResults_Text;
	}

	/// <summary>Overrides the Microsoft.SharePoint.WebPartPages.WebPart.OnInit method. The OnInit method raises the System.Web.UI.Control.Init event that occurs as this Web Part is instantiated.</summary>
	/// <param name="sender">The sender of the event.</param>
	/// <param name="e">A System.EventArgs object that contains the event data.</param>
	protected override void OnInit(object sender, EventArgs e)
	{
		StopProcessingRequestIfNotNeeded();
		if (!base.UnderPortalSite)
		{
			return;
		}
		base.ShouldEncodeUrlBasePath = true;
		bool flag = false;
		try
		{
			string name = PrefixPartSpecificID("mvth");
			if (Page.Request.Form[name] != null)
			{
				m_strViewType = Page.Request.Form[name].ToString();
				HttpCookie httpCookie = new HttpCookie("spsSViewType", m_strViewType);
				httpCookie.Expires = DateTime.Now.AddMonths(1);
				httpCookie.Path = Page.Request.Path;
				Page.Response.Cookies.Add(httpCookie);
			}
			else
			{
				m_strViewType = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetCookie(Page, "spsSViewType");
				flag = "slv" == m_strViewType;
			}
			if ("slv" == m_strViewType)
			{
				base.ColumnURIs = "urn:schemas.microsoft.com:fulltextqueryinfo:displaytitle;\r\n\t\t\t\t\t\t\t\turn:schemas-microsoft-com:office:office#Author;\r\n\t\t\t\t\t\t\t\tDAV:getlastmodified DESC;\r\n\t\t\t\t\t\t\t";
				base.ColumnDisplayNames = "%__resource(QueryBase_ColumnDisplayNameTitle_Label)__%;\r\n\t\t\t\t\t\t\t\t%__resource(QueryBase_ColumnDisplayNameAuthorContact_Label)__%;\r\n\t\t\t\t\t\t\t\t%__resource(QueryBase_ColumnDisplayNameDate_Label)__%";
				SupportRowSeparator = true;
				RowNumberForEachItem = 1;
				base.ColumnNumberForEachItem = 3;
				IconColumnWidth = "40px";
				base.ColumnWidths = "";
				base.GetHrefOnClient = false;
				base.LastColumnAlign = "";
				base.SpacingStyleSheetID = 60;
			}
		}
		catch (Exception ex)
		{
			m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Info, ex.ToString());
		}
		base.OnInit(sender, e);
		if (flag)
		{
			m_bShowDetail = false;
		}
	}

	private void ReSortGroupBeforeRenderForAuthor(ref Microsoft.SharePoint.Portal.WebControls.GroupRenderInfo[] rgGRI)
	{
		ArrayList arrayList = new ArrayList();
		Hashtable hashtable = new Hashtable();
		int num = -1;
		int nTotalGroupNumber = m_nTotalGroupNumber;
		string locResourceString = GetLocResourceString(LocStringId.QueryBase_GroupByAuthorNoAuthor_Label);
		for (int i = 0; i < nTotalGroupNumber; i++)
		{
			string strGroupKey = rgGRI[i].gki.strGroupKey;
			if (locResourceString == strGroupKey)
			{
				num = i;
			}
			else if (!string.IsNullOrEmpty(strGroupKey))
			{
				hashtable.Add(strGroupKey, i);
				arrayList.Add(strGroupKey);
			}
		}
		arrayList.Sort();
		Microsoft.SharePoint.Portal.WebControls.GroupRenderInfo[] array = new Microsoft.SharePoint.Portal.WebControls.GroupRenderInfo[nTotalGroupNumber];
		for (int i = 0; i < arrayList.Count; i++)
		{
			array[i] = rgGRI[(int)hashtable[arrayList[i]]];
		}
		if (num >= 0)
		{
			array[nTotalGroupNumber - 1] = rgGRI[num];
		}
		rgGRI = array;
	}

	private void ReSortGroupBeforeRenderForDate(ref Microsoft.SharePoint.Portal.WebControls.GroupRenderInfo[] rgGRI)
	{
		string[] array = new string[12]
		{
			DataResultBase.m_csLocPeopleGroupTitle,
			GetLocResourceString(LocStringId.QueryBase_GroupByDateToday_Label),
			GetLocResourceString(LocStringId.QueryBase_GroupByDateYesterday_Label),
			GetLocResourceString(LocStringId.QueryBase_GroupByDateThisWeek_Label),
			GetLocResourceString(LocStringId.QueryBase_GroupByDateLastWeek_Label),
			GetLocResourceString(LocStringId.QueryBase_GroupByDateThisMonth_Label),
			GetLocResourceString(LocStringId.QueryBase_GroupByDateLastMonth_Label),
			GetLocResourceString(LocStringId.QueryBase_GroupByDateThisYear_Label),
			GetLocResourceString(LocStringId.QueryBase_GroupByDateLastYear_Label),
			GetLocResourceString(LocStringId.QueryBase_GroupByDateNYearsAgo_Label),
			GetLocResourceString(LocStringId.QueryBase_GroupByDateLongAgo_Label),
			GetLocResourceString(LocStringId.QueryBase_GroupByDateOthers_Label)
		};
		int nTotalGroupNumber = m_nTotalGroupNumber;
		Hashtable hashtable = new Hashtable();
		for (int i = 0; i < array.Length; i++)
		{
			hashtable.Add(array[i], i);
		}
		for (int i = 0; i < nTotalGroupNumber - 1; i++)
		{
			for (int j = 1; j < nTotalGroupNumber - i; j++)
			{
				if ((int)hashtable[rgGRI[j - 1].gki.strGroupKey] > (int)hashtable[rgGRI[j].gki.strGroupKey])
				{
					Microsoft.SharePoint.Portal.WebControls.GroupRenderInfo groupRenderInfo = rgGRI[j - 1];
					rgGRI[j - 1] = rgGRI[j];
					rgGRI[j] = groupRenderInfo;
				}
			}
		}
	}

	internal override void ReSortGroupBeforeRender(ref Microsoft.SharePoint.Portal.WebControls.GroupRenderInfo[] rgGRI)
	{
		string curGroupByValue = GetCurGroupByValue();
		if (("urn:schemas-microsoft-com:office:office#Author" != curGroupByValue && "DAV:getlastmodified" != curGroupByValue) || m_strCurrentSortBy.IndexOf("urn:schemas.microsoft.com:fulltextqueryinfo:rank") < 0)
		{
			return;
		}
		try
		{
			if ("urn:schemas-microsoft-com:office:office#Author" == curGroupByValue)
			{
				ReSortGroupBeforeRenderForAuthor(ref rgGRI);
			}
			else if ("DAV:getlastmodified" == curGroupByValue)
			{
				ReSortGroupBeforeRenderForDate(ref rgGRI);
			}
		}
		catch
		{
		}
	}

	internal override void CreateManagementToolBarControl()
	{
		m_ctrlManagementToolBar = new LiteralControl();
		Controls.Add(m_ctrlManagementToolBar);
	}

	internal override void PreRenderManagementControl()
	{
		StopProcessingRequestIfNotNeeded();
		StringBuilder stringBuilder = AcquireStringBuilder(128);
		stringBuilder.Append("\r\n\t\t\t\t<TABLE style=\"margin-top:");
		stringBuilder.Append(GetSpacing(Microsoft.SharePoint.Portal.WebControls.SpacingStyle.VAboveMgmtCtrls));
		stringBuilder.Append("\" cellSpacing=\"0\" cellPadding=\"0\" width=\"100%\">\r\n<tr><td style=\"padding-left:");
		stringBuilder.Append(GetSpacing(Microsoft.SharePoint.Portal.WebControls.SpacingStyle.PartPaddingLeft));
		stringBuilder.Append("\" class=\"ms-descriptiontext\">");
		RenderSearchSummary(stringBuilder);
		stringBuilder.Append("</td>\r\n\t\t\t\t\t</tr>\r\n\t\t\t\t</TABLE> <!-- End of management toolbar -->\r\n\t\t\t");
		((LiteralControl)m_ctrlManagementToolBar).Text = SPHttpUtility.NoEncode(stringBuilder.ToString());
		ReleaseStringBuilder(stringBuilder);
	}

	private void AddOfficeCookiesIf()
	{
		string cookie = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetCookie(Page, "OfficeSearchProviderPath");
		if (cookie == null || cookie.ToLower(CultureInfo.InvariantCulture).IndexOf(Page.Request.Path.ToLower(CultureInfo.InvariantCulture)) < 0)
		{
			string siteTitle = m_si.SiteTitle;
			string value = PortalContext.Current.CentralSiteId.ToString();
			string value2 = m_si.SiteDefaultFullUrl + "/_vti_bin/search.asmx";
			string value3 = Assembly.GetExecutingAssembly().GetName().Version.ToString();
			HttpCookie httpCookie = new HttpCookie("OfficeSearchProviderPath", value2);
			httpCookie.Expires = DateTime.Now.AddMonths(120);
			httpCookie.Path = Page.Request.Path;
			Page.Response.Cookies.Add(httpCookie);
			httpCookie = new HttpCookie("SearchProviderID", value);
			httpCookie.Expires = DateTime.Now.AddMonths(120);
			httpCookie.Path = Page.Request.Path;
			Page.Response.Cookies.Add(httpCookie);
			httpCookie = new HttpCookie("SearchProviderName", siteTitle);
			httpCookie.Expires = DateTime.Now.AddMonths(120);
			httpCookie.Path = Page.Request.Path;
			Page.Response.Cookies.Add(httpCookie);
			httpCookie = new HttpCookie("SharepointPortalVersion", value3);
			httpCookie.Expires = DateTime.Now.AddMonths(120);
			httpCookie.Path = Page.Request.Path;
			Page.Response.Cookies.Add(httpCookie);
		}
	}

	/// <summary>Overrides the Microsoft.SharePoint.WebPartPages.WebPart.OnPreRender method. The OnPreRender method raises the System.Web.UI.Control.PreRender event that occurs immediately before the Web Part is rendered to its containing Web Part page.</summary>
	/// <param name="sender">The sender of the event.</param>
	/// <param name="e">A System.EventArgs object that contains the event data.</param>
	protected override void OnPreRender(object sender, EventArgs e)
	{
		if (!base.UnderPortalSite)
		{
			return;
		}
		AddOfficeCookiesIf();
		base.OnPreRender(sender, e);
		try
		{
			Control control = Page.FindControl("spsPageTitleIcon");
			if (control != null && control is Image image)
			{
				if (GetTotalResultRowNumber() <= 0)
				{
					image.ImageUrl = "/_layouts/" + NumberFormatInfo.CurrentInfo.ToString() + "/images/noresult.gif";
				}
				else
				{
					image.ImageUrl = "/_layouts/images/spssearch.gif";
				}
			}
			if (!string.IsNullOrEmpty(m_strSimplifiedSearchSummary))
			{
				Control control2 = Page.FindControl("HeadingTitle");
				if (control2 != null && control2 is LocString locString)
				{
					locString.Text = m_strSimplifiedSearchSummary;
				}
			}
		}
		catch (Exception ex)
		{
			m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Fatal, GetLocResourceString(LocStringId.QueryBase_ErrorRenderingResult_Text));
			m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Info, ex.ToString());
		}
	}

	internal override bool IsDescriptionToggleRow(int iRow)
	{
		if (iRow != 1)
		{
			return iRow == 2;
		}
		return true;
	}

	internal override string GenerateHtmlResultHeaderForItemIcon()
	{
		if ("slv" == m_strViewType)
		{
			return SPHttpUtility.HtmlEncode(GetLocResourceString(LocStringId.QueryBase_ColumnDisplayNameDetail_Label));
		}
		return base.GenerateHtmlResultHeaderForItemIcon();
	}

	/// <summary>Generates the HTML for the icon for the specified DataRow in the search result set.</summary>
	/// <returns>String that contains HTML for the icon to be displayed for each matching item.</returns>
	/// <param name="objectDataRow">DataRow that represents a single item.</param>
	/// <param name="iIndexOfItemInDataSet">Index of row in the result DataSet.</param>
	/// <param name="iIndexOfItemInGroup">Index of an item in a group when grouping is enabled. This index is used to expand and collapse groups of results.</param>
	/// <param name="strElemIDPrefix">This element is used for HTML automation and is reserved for internal use only.</param>
	protected override string GenerateHtmlForItemIcon(DataRow objectDataRow, int iIndexOfItemInDataSet, int iIndexOfItemInGroup, string strElemIDPrefix)
	{
		if (objectDataRow == null)
		{
			return "";
		}
		if ("slv" == m_strViewType)
		{
			string text = "<img border=0 src=\"" + Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeTrustedAttributeValueUrl(SafeGetResourceFileUrl(ResourceFileContext.SharedImage, "edititem.gif")) + "\"/>";
			if ("urn:content-class:SPSPeople" != m_strCurrentRowContentClass && "urn:content-classes:SPSCategory" != m_strCurrentRowContentClass)
			{
				return " <A href=\"" + Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeTrustedAttributeValueUrl(GetMoreInfoLink(objectDataRow, m_strCurrentRowUrl)) + "\">" + text + "</A>";
			}
			return "";
		}
		return base.GenerateHtmlForItemIcon(objectDataRow, iIndexOfItemInDataSet, iIndexOfItemInGroup, strElemIDPrefix);
	}

	/// <summary>Generates the HTML for one row for the specified DataRow in the search result set.</summary>
	/// <param name="oneDataRow">DataRow that represents the item in the result set.</param>
	/// <param name="sbRenderRowHtml">StringBuilder that contains the HTML for the specified row.</param>
	/// <param name="rowID">Index of the row of data to generate. 0 indicates that the first HTML table row.</param>
	/// <param name="strStyleClass">Style from the style sheet that applies to this row. This parameter is reserved for internal use.</param>
	/// <param name="iIndexOfItemInDataSet">Index of this item in the result set to render. 0 represents the first item.</param>
	/// <param name="iIndexOfItemInGroup">Index of this item in its group. This value is used to expand and collapse the result group in the browser.</param>
	protected override void GenerateHtmlOneRowForOneItem(DataRow oneDataRow, StringBuilder sbRenderRowHtml, int rowID, string strStyleClass, int iIndexOfItemInDataSet, int iIndexOfItemInGroup)
	{
		if (m_strCurrentRowContentClass == "urn:content-class:SPSPeople")
		{
			GenerateHtmlOneRowForOneItemPeople(oneDataRow, sbRenderRowHtml, rowID, strStyleClass, iIndexOfItemInDataSet, iIndexOfItemInGroup);
		}
		else
		{
			GenerateHtmlOneRowForOneItemStandard(oneDataRow, sbRenderRowHtml, rowID, strStyleClass, iIndexOfItemInDataSet, iIndexOfItemInGroup);
		}
	}

	private void GenerateHtmlOneRowForOneItemPeople(DataRow oneDataRow, StringBuilder sbRenderRowHtml, int rowID, string strStyleClass, int iIndexOfItemInDataSet, int iIndexOfItemInGroup)
	{
		string text = GenerateHtmlElementID("_i" + iIndexOfItemInDataSet + "_g" + iIndexOfItemInGroup);
		_ = text + "_i";
		_ = text + "_u";
		switch (rowID)
		{
		case 0:
			base.GenerateHtmlOneRowForOneItem(oneDataRow, sbRenderRowHtml, rowID, strStyleClass, iIndexOfItemInDataSet, iIndexOfItemInGroup);
			break;
		case 1:
		{
			sbRenderRowHtml.Append(base.HtmlTableCellBeforeFirstColumn);
			string text2 = string.Empty;
			sbRenderRowHtml.Append("<td colspan=");
			sbRenderRowHtml.Append((base.TotalColumnNumber - base.ColSpanBeforeFirstColumn - 1).ToString());
			sbRenderRowHtml.Append(" style=\"padding-left:");
			sbRenderRowHtml.Append(GetSpacing(Microsoft.SharePoint.Portal.WebControls.SpacingStyle.FirstColumnPaddingLeft));
			sbRenderRowHtml.Append("\" class=\"ms-descriptiontext\">");
			if (oneDataRow["urn:schemas.microsoft.com:fulltextqueryinfo:PictureURL"] != null && DBNull.Value != oneDataRow["urn:schemas.microsoft.com:fulltextqueryinfo:PictureURL"])
			{
				text2 = (string)oneDataRow["urn:schemas.microsoft.com:fulltextqueryinfo:PictureURL"];
				if (text2.Length > 0)
				{
					if (!Page.ClientScript.IsClientScriptBlockRegistered("resizeprofileimg"))
					{
						Page.ClientScript.RegisterClientScriptBlock(GetType(), "resizeprofileimg", PropertyImage.ResizeScript());
					}
					string text3 = "Pic" + text;
					string value = "imgResizeMaxHW('" + SPHttpUtility.EcmaScriptStringLiteralEncode(text3) + "', 48, 48);";
					m_strResizePeoplePics.Append(value);
					m_strResizePeoplePics.Append("\n");
					PortalApplication.GetContext();
					sbRenderRowHtml.Append("\r\n<table cellspacing=0 cellpadding=0>\r\n\t<tr><td valign=top>\r\n\t<table cellspacing=0 cellpadding=0 style=\"table-layout: fixed\" width=\"48\" id=\"table" + text3 + "\">\r\n\t\t<tr id=\"" + text3 + "_TR\" height=\"48\">\r\n\t\t\t<td valign=top>\r\n\t\t\t\t<img id=\"");
					sbRenderRowHtml.Append(text3);
					sbRenderRowHtml.Append("\" src=\"");
					sbRenderRowHtml.Append(Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeAttributeValueUrlInSearch(text2, bCheckUri: true));
					sbRenderRowHtml.Append("\" alt=\"");
					sbRenderRowHtml.Append(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.QueryBase_SearchQuerySummaryOnlyPicturesType_Text));
					sbRenderRowHtml.Append("\" onload=\"");
					sbRenderRowHtml.Append(value);
					sbRenderRowHtml.Append("\">\r\n\t\t\t</td>\r\n\t\t</tr>\r\n\t</table>\r\n\t</td>\r\n\t<td style=\"padding-left:7px\" class=\"ms-descriptiontext\" valign=top>\r\n");
				}
			}
			if (oneDataRow["urn:schemas-microsoft-com:sharepoint:portal:profile:Department"] != null && DBNull.Value != oneDataRow["urn:schemas-microsoft-com:sharepoint:portal:profile:Department"])
			{
				sbRenderRowHtml.Append(SPHttpUtility.HtmlEncode(oneDataRow["urn:schemas-microsoft-com:sharepoint:portal:profile:Department"].ToString()));
				sbRenderRowHtml.Append("<br/>");
			}
			if (oneDataRow["urn:schemas-microsoft-com:sharepoint:portal:profile:WorkPhone"] != null && DBNull.Value != oneDataRow["urn:schemas-microsoft-com:sharepoint:portal:profile:WorkPhone"])
			{
				sbRenderRowHtml.Append(SPHttpUtility.HtmlEncode(oneDataRow["urn:schemas-microsoft-com:sharepoint:portal:profile:WorkPhone"].ToString()));
				sbRenderRowHtml.Append("<br/>");
			}
			if (oneDataRow[m_AboutMeURI] != null && DBNull.Value != oneDataRow[m_AboutMeURI])
			{
				string text4 = oneDataRow[m_AboutMeURI].ToString();
				if (text4.Length > 0)
				{
					text4 = Microsoft.SharePoint.Portal.WebControls.SearchCommon.TrimAndChopStringBySize(text4, 300);
					sbRenderRowHtml.Append(SPHttpUtility.HtmlEncode(text4));
				}
			}
			if (text2 != null && text2.Length > 0)
			{
				sbRenderRowHtml.Append("\r\n\t\t</td></tr>\r\n\t</table>");
			}
			sbRenderRowHtml.Append("</td>");
			break;
		}
		case 3:
			GenerateHtmlOneRowForOneItemStandard(oneDataRow, sbRenderRowHtml, rowID, strStyleClass, iIndexOfItemInDataSet, iIndexOfItemInGroup);
			break;
		}
	}

	private void GenerateHtmlOneRowForOneItemStandard(DataRow oneDataRow, StringBuilder sbRenderRowHtml, int rowID, string strStyleClass, int iIndexOfItemInDataSet, int iIndexOfItemInGroup)
	{
		string text = GenerateHtmlElementID("_i" + iIndexOfItemInDataSet + "_g" + iIndexOfItemInGroup);
		_ = text + "_i";
		_ = text + "_u";
		if (rowID == 0)
		{
			base.GenerateHtmlOneRowForOneItem(oneDataRow, sbRenderRowHtml, rowID, strStyleClass, iIndexOfItemInDataSet, iIndexOfItemInGroup);
		}
		else if (1 == rowID)
		{
			string text2 = string.Empty;
			object obj;
			if ("STS_ListItem_PictureLibrary" == m_strCurrentRowContentClass)
			{
				obj = (IsResultTableContainsColumn("DAV:getcontenttype") ? GetDataRowColumnValue(oneDataRow, "DAV:getcontenttype") : null);
				if (obj != null && DBNull.Value != obj)
				{
					string text3 = obj.ToString();
					obj = (IsResultTableContainsColumn("urn:schemas.microsoft.com:fulltextqueryinfo:PictureURL") ? GetDataRowColumnValue(oneDataRow, "urn:schemas.microsoft.com:fulltextqueryinfo:PictureURL") : null);
					string text4 = ((obj != null && DBNull.Value != obj) ? obj.ToString() : null);
					if (text3.IndexOf("image/") >= 0 && !string.IsNullOrEmpty(text4))
					{
						string empty = string.Empty;
						int num = 0;
						int num2 = 0;
						try
						{
							num = decimal.ToInt16((decimal)oneDataRow["urn:schemas-microsoft-com:office:office#ows_ImageWidth"]);
							num2 = decimal.ToInt16((decimal)oneDataRow["urn:schemas-microsoft-com:office:office#ows_ImageHeight"]);
						}
						catch (Exception)
						{
						}
						int num3 = text4.LastIndexOf('/');
						int num4 = text4.LastIndexOf('.');
						string firstString = ((num4 > 0) ? text4.Substring(num4 + 1) : string.Empty);
						if (num > 160 || num2 > 160 || StringSupport.StringCompareInvariantCulture(firstString, "tif", ignoreCase: true) == 0 || StringSupport.StringCompareInvariantCulture(firstString, "tiff", ignoreCase: true) == 0)
						{
							if (num3 > 0 && num4 > 0 && num4 > num3)
							{
								string text5 = text4.Substring(num3 + 1, num4 - num3 - 1) + "_" + text4.Substring(num4 + 1) + ".jpg";
								empty = text4.Substring(0, num3) + "/_t/" + text5;
							}
							else
							{
								empty = "#";
							}
						}
						else
						{
							empty = text4;
						}
						text2 = "<Br><a href=\"" + Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeTrustedAttributeValueUrl(m_strCurrentRowUrl) + "\"</a><img alt=\"STS Image\" border=0 src=\"" + Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeTrustedAttributeValueUrl(empty) + "\"></a>";
					}
				}
			}
			sbRenderRowHtml.Append(base.HtmlTableCellBeforeFirstColumn);
			sbRenderRowHtml.Append("<td colspan=");
			sbRenderRowHtml.Append((base.TotalColumnNumber - base.ColSpanBeforeFirstColumn - 1).ToString());
			sbRenderRowHtml.Append(" style=\"padding-left:");
			sbRenderRowHtml.Append(GetSpacing(Microsoft.SharePoint.Portal.WebControls.SpacingStyle.FirstColumnPaddingLeft));
			sbRenderRowHtml.Append("\" class=\"ms-descriptiontext\">");
			if (Microsoft.SharePoint.Portal.WebControls.SearchCommon.IsContentClassListing(m_strCurrentRowContentClass) && IsResultTableContainsColumn("urn:schemas-microsoft-com:sharepoint:portal:area:Path") && IsResultTableContainsColumn("urn:schemas-microsoft-com:sharepoint:portal:area:CategoryUrlNavigation") && IsResultTableContainsColumn("urn:schemas-microsoft-com:publishing:CategoryTitle"))
			{
				string locResourceString = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(LocStringId.SearchResult_DescriptionSPSListingBase_Label);
				object dataRowColumnValue = GetDataRowColumnValue(oneDataRow, "urn:schemas-microsoft-com:sharepoint:portal:area:Path");
				object dataRowColumnValue2 = GetDataRowColumnValue(oneDataRow, "urn:schemas-microsoft-com:sharepoint:portal:area:CategoryUrlNavigation");
				object dataRowColumnValue3 = GetDataRowColumnValue(oneDataRow, "urn:schemas-microsoft-com:publishing:CategoryTitle");
				if (dataRowColumnValue != null && DBNull.Value != dataRowColumnValue && dataRowColumnValue.ToString().Length > 0)
				{
					string text6 = Microsoft.SharePoint.Portal.WebControls.SearchCommon.FormatCategoryPath(dataRowColumnValue.ToString());
					if (dataRowColumnValue2 != null && DBNull.Value != dataRowColumnValue2 && dataRowColumnValue2.ToString().Length > 0 && dataRowColumnValue3 != null && DBNull.Value != dataRowColumnValue3 && dataRowColumnValue3.ToString().Length > 0)
					{
						StringBuilder stringBuilder = AcquireStringBuilder(256);
						string text7 = dataRowColumnValue3.ToString();
						int num5 = text6.LastIndexOf(text7);
						text6 = ((num5 < 0) ? string.Empty : text6.Substring(0, num5));
						stringBuilder.Append(SPHttpUtility.HtmlEncode(text6));
						stringBuilder.Append("<a href=\"");
						stringBuilder.Append(Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeTrustedAttributeValueUrl(dataRowColumnValue2.ToString()));
						stringBuilder.Append("\">");
						stringBuilder.Append(SPHttpUtility.HtmlEncode(text7));
						stringBuilder.Append("</a>");
						sbRenderRowHtml.Append(SPHttpUtility.HtmlEncode(locResourceString).Replace("%1", stringBuilder.ToString()));
						ReleaseStringBuilder(stringBuilder);
					}
					else
					{
						sbRenderRowHtml.Append(SPHttpUtility.HtmlEncode(locResourceString.Replace("%1", text6)));
					}
					sbRenderRowHtml.Append("<br/>");
				}
			}
			obj = (IsResultTableContainsColumn("urn:schemas.microsoft.com:fulltextqueryinfo:description") ? GetDataRowColumnValue(oneDataRow, "urn:schemas.microsoft.com:fulltextqueryinfo:description") : null);
			string text8 = string.Empty;
			if (IsResultTableContainsColumn("urn:schemas.microsoft.com:fulltextqueryinfo:description") && obj != null && DBNull.Value != obj)
			{
				text8 = Microsoft.SharePoint.Portal.WebControls.SearchCommon.TrimAndChopStringBySize(obj.ToString(), 180);
			}
			if (text2.Length > 0)
			{
				sbRenderRowHtml.Append(text2);
				sbRenderRowHtml.Append("<br>");
			}
			if (text8.Length > 0)
			{
				sbRenderRowHtml.Append(SPHttpUtility.HtmlEncode(text8));
			}
			sbRenderRowHtml.Append("</td><td></td>\n");
		}
		else if (2 == rowID)
		{
			GenerateHtmlForUrlAndSize(sbRenderRowHtml, oneDataRow, text);
		}
	}

	/// <summary>Generates the HTML that is displayed for a table cell in a table row for the specified DataRow in the search result set. This position in the rendered HTML results contains the path to the specified item.</summary>
	/// <param name="oneDataRow">Reference to the DataRow in the result set.</param>
	/// <param name="strColumnHtml">StringBuilder that contains the HTML for the specified column. HTML is appended to this string.</param>
	/// <param name="iColumn">Index of the column with HTML content to modify.</param>
	protected override void GenerateHtmlForRowColumn(DataRow oneDataRow, StringBuilder strColumnHtml, int iColumn)
	{
		if (m_rgColumnURIs == null || iColumn >= m_rgColumnURIs.Length || !IsResultTableContainsColumn(m_rgColumnURIs[iColumn]))
		{
			return;
		}
		switch (iColumn)
		{
		case 0:
			if (!string.IsNullOrEmpty(m_strCurrentRowUrl))
			{
				strColumnHtml.Append("<a accesskey=\"");
				strColumnHtml.Append(HttpEncodingUtility.HtmlAttributeEncode(Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(LocStringId.QueryBase_ItemRow_AccessKey)));
				strColumnHtml.Append("\" id=\"_t\" href=\"");
				strColumnHtml.Append(m_strCurrentRowUrlForAttributeValueUrl);
				strColumnHtml.Append("\"");
				if (base.OpenNewWindowForMatchingItems)
				{
					strColumnHtml.Append(" target=\"_blank\"");
				}
				strColumnHtml.Append(">");
				strColumnHtml.Append(SPHttpUtility.HtmlEncode(GetSearchDisplayTitle(oneDataRow, m_rgColumnURIs[iColumn], m_strCurrentRowUrl)));
				strColumnHtml.Append("</a>");
				if (IsBestBet(oneDataRow))
				{
					strColumnHtml.Append("<img style=\"padding-left:10px\" alt=\"");
					strColumnHtml.Append(HttpEncodingUtility.HtmlAttributeEncode(GetLocResourceString(LocStringId.SearchResult_BestBetAlt_Text)));
					strColumnHtml.Append("\" src=\"");
					strColumnHtml.Append(Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeTrustedAttributeValueUrl(SafeGetResourceFileUrl(ResourceFileContext.SharedImage, "STAR.gif")));
					strColumnHtml.Append("\">");
				}
			}
			else
			{
				object dataRowColumnValue = GetDataRowColumnValue(oneDataRow, m_rgColumnURIs[iColumn]);
				if (dataRowColumnValue != null && DBNull.Value != dataRowColumnValue && string.Empty != dataRowColumnValue.ToString())
				{
					strColumnHtml.Append(SPHttpUtility.HtmlEncode(dataRowColumnValue.ToString()));
				}
			}
			break;
		case 1:
		{
			object dataRowColumnValue;
			if (m_strCurrentRowContentClass == "urn:content-class:SPSPeople")
			{
				dataRowColumnValue = (IsResultTableContainsColumn("urn:schemas-microsoft-com:sharepoint:portal:profile:Title") ? GetDataRowColumnValue(oneDataRow, "urn:schemas-microsoft-com:sharepoint:portal:profile:Title") : null);
				if (dataRowColumnValue != null && DBNull.Value != dataRowColumnValue)
				{
					strColumnHtml.Append("<span class=\"ms-descriptiontext\">");
					strColumnHtml.Append(SPHttpUtility.HtmlEncode(dataRowColumnValue.ToString()));
					strColumnHtml.Append("</span>");
				}
				break;
			}
			dataRowColumnValue = GetDataRowColumnValue(oneDataRow, m_rgColumnURIs[iColumn]);
			if (dataRowColumnValue != null && DBNull.Value != dataRowColumnValue && string.Empty != dataRowColumnValue.ToString())
			{
				strColumnHtml.Append("<a id=\"_a\" href=\"");
				strColumnHtml.Append(base.TargetPeoplePivotingPage);
				strColumnHtml.Append(SPHttpUtility.UrlKeyValueEncode(dataRowColumnValue.ToString()));
				strColumnHtml.Append("&");
				strColumnHtml.Append("sr");
				strColumnHtml.Append("=1");
				strColumnHtml.Append("\">");
				strColumnHtml.Append(SPHttpUtility.HtmlEncode(dataRowColumnValue.ToString()));
				strColumnHtml.Append("</a>");
			}
			else
			{
				strColumnHtml.Append("&nbsp;");
			}
			break;
		}
		case 2:
		{
			if (!("urn:content-class:SPSPeople" != m_strCurrentRowContentClass))
			{
				break;
			}
			object dataRowColumnValue = GetDataRowColumnValue(oneDataRow, m_rgColumnURIs[iColumn]);
			if (dataRowColumnValue != null && DBNull.Value != dataRowColumnValue && string.Empty != dataRowColumnValue.ToString())
			{
				try
				{
					strColumnHtml.Append(SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.SearchCommon.FormatUTCTimeToTodayYesterday(m_si, Convert.ToDateTime(dataRowColumnValue), DateTimeFormatString)));
					break;
				}
				catch
				{
					strColumnHtml.Append(SPHttpUtility.HtmlEncode(dataRowColumnValue.ToString()));
					break;
				}
			}
			break;
		}
		}
	}

	internal override string GenerateHtmlResultFooter()
	{
		if (m_strResizePeoplePics.Length > 0)
		{
			Page.ClientScript.RegisterClientScriptBlock(GetType(), "ResizePeopleImages_Script", "<script>\nfunction ResizePeopleImages() {\n" + m_strResizePeoplePics.ToString() + " }</script>");
			Page.ClientScript.RegisterStartupScript(GetType(), "ResizePeopleImages_Start", "<script>setTimeout('ResizePeopleImages()', 1);</script>");
		}
		string value = GenerateHtmlForPagingControl();
		if (string.IsNullOrEmpty(value))
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = AcquireStringBuilder(256);
		stringBuilder.Append(GetHTMLRowForSectionLineSeparator(base.TotalColumnNumber - 1));
		stringBuilder.Append("<tr><td style=\"padding-left:");
		stringBuilder.Append(GetSpacing(Microsoft.SharePoint.Portal.WebControls.SpacingStyle.PartPaddingLeft));
		stringBuilder.Append("\" class=\"ms-descriptiontext ms-gray\" colspan=\"");
		stringBuilder.Append((base.TotalColumnNumber - 2).ToString());
		stringBuilder.Append("\">\n");
		RenderQueryTime(stringBuilder);
		stringBuilder.Append("</td>");
		stringBuilder.Append("<td colspan=\"2\" nowrap align=\"");
		stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(SiteInfo.GetRightAlignValue()));
		stringBuilder.Append("\">");
		stringBuilder.Append(value);
		stringBuilder.Append("</td>\n</tr>\n");
		stringBuilder.Append(base.GenerateHtmlResultFooter());
		string result = stringBuilder.ToString();
		ReleaseStringBuilder(stringBuilder);
		return result;
	}

	/// <summary>Generates the SQL Full-Text Search Syntax query that produces the current result set.</summary>
	/// <returns>A string that contains the SQL Full-Text Search Syntax query that produces the current result set.</returns>
	/// <param name="strKeyword">List of keywords specified for this query.</param>
	/// <param name="rgScopeList">List of search scopes specified for this query.</param>
	/// <param name="strWhereAndPart">WHERE clause for the query.</param>
	/// <param name="strSavedQuery">Out parameter that receives the return value from this method.</param>
	protected override string GenerateQueryString(string strKeyword, ArrayList rgScopeList, string strWhereAndPart, out string strSavedQuery)
	{
		if (strKeyword == null || strKeyword.Trim() == string.Empty)
		{
			base.QueryTemplateWherePart = "where (%__sourcegroups__%) %__morewhereCondition__%";
			base.ShouldPrefixAndOnQueryWhereCondition = false;
		}
		return base.GenerateQueryString(strKeyword, rgScopeList, strWhereAndPart, out strSavedQuery);
	}

	internal override void RenderSearchSummary(StringBuilder sbReturn)
	{
		if (m_endRowsOfCurrentPage >= m_startRowsOfCurrentPage)
		{
			int num = m_endRowsOfCurrentPage + 1;
			string text = ((!m_bHasMoreResults) ? GetLocResourceString(LocStringId.QueryBase_SearchQuerySummaryStatics_Text) : GetLocResourceString(LocStringId.QueryBase_SearchQuerySummaryStaticsMore_Text));
			text = text.Replace("%1", (m_startRowsOfCurrentPage + 1).ToString()).Replace("%2", (m_endRowsOfCurrentPage + 1).ToString()).Replace("%3", num.ToString())
				.Replace("%4", GetCurrentSortBy())
				.Replace("%5", m_strCurrentGroupByKey);
			if (!string.IsNullOrEmpty(m_strSpecialSearchSummary))
			{
				sbReturn.Append(SPHttpUtility.HtmlEncode(m_strSpecialSearchSummary));
				sbReturn.Append("<br/>");
			}
			sbReturn.Append(SPHttpUtility.HtmlEncode(text));
		}
	}

	internal override string GetDisplayHtmlForNoResults()
	{
		if (DesignTimeHtmlProviderHelper.IsRenderingDesignTime)
		{
			return SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(GetLocResourceString(LocStringId.SearchResult_NoResultsToDisplayInDesignTime_Text));
		}
		ArrayList arrayList = new ArrayList();
		if (m_curPageNumber > 0)
		{
			arrayList.Add(GetLocResourceString(LocStringId.SearchResult_WarningNoMatchingResultsIndexUpdate_Text));
		}
		else if (!string.IsNullOrEmpty(m_strQueryInputs) && "None" != m_strQueryInputs)
		{
			Hashtable hashtable = Microsoft.SharePoint.Portal.WebControls.SearchCommon.SplitDecodeUrlParamString(m_strQueryInputs);
			if (m_strKeywords != null && string.Empty != m_strKeywords)
			{
				arrayList.Add(GetLocResourceString(LocStringId.SearchResult_WarningNoMatchingResultsSyntaxError_Text));
			}
			if (!m_bAllSearchSourcesSelected && hashtable.Contains("s"))
			{
				arrayList.Add(GetLocResourceString(LocStringId.SearchResult_WarningNoMatchingResultsNotAllScopesSelected_Text));
			}
			if (hashtable.Contains("d") || hashtable.Contains("pt") || hashtable.Contains("tp") || hashtable.Contains("w"))
			{
				arrayList.Add(GetLocResourceString(LocStringId.SearchResult_WarningNoMatchingResultsAdvSearch_Text));
			}
		}
		if (arrayList.Count > 0)
		{
			StringBuilder stringBuilder = AcquireStringBuilder(256);
			stringBuilder.Append("<table class=\"ms-descriptiontext\"><tr><td colspan=\"2\">");
			stringBuilder.Append(SPHttpUtility.HtmlEncode(GetLocResourceString(LocStringId.SearchResult_WarningNoMatchingResultsWithReason_Text)));
			stringBuilder.Append("</td></tr>");
			foreach (object item in arrayList)
			{
				stringBuilder.Append("<tr><td></td><td><li>");
				stringBuilder.Append(SPHttpUtility.HtmlEncode(item.ToString()));
				stringBuilder.Append("</li></td></tr>");
			}
			stringBuilder.Append("</table>");
			string result = stringBuilder.ToString();
			ReleaseStringBuilder(stringBuilder);
			return result;
		}
		return SPHttpUtility.HtmlEncode(base.TextForNoResults);
	}
}

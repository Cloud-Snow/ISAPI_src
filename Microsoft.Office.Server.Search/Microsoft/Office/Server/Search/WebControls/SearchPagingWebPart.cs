using System;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Xml.Serialization;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Represents a user interface (UI) control that displays the paging functionality for search results in the Enterprise Search UI.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ComVisible(false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:SearchPagingWebPart")]
public sealed class SearchPagingWebPart : WebPart, IDesignTimeHtmlProvider
{
	private QueryManager m_qdra;

	private Microsoft.Office.Server.Search.WebControls.IQueryUIError m_error;

	private bool m_bForceOnInit = true;

	private bool m_bIsSrhdcError;

	private bool m_isrtl;

	private int uiVersion = 4;

	private short _MaxBeforeCurrent = 4;

	private short _MaxAfterCurrent = 3;

	private string _PreviousLabel;

	private string _PreviousLinkUrl = "/_layouts/images/prev.png";

	private string _PreviousLinkRTL = "/_layouts/images/next.png";

	private string _NextLabel;

	private string _NextLinkUrl = "/_layouts/images/next.png";

	private string _NextLinkRTL = "/_layouts/images/prev.png";

	private bool _showMessages;

	private QueryId _qryId;

	/// <summary>Gets or sets the maximum number of results that can be paged through preceding the current page.</summary>
	/// <returns>The maximum number of results that can be paged through preceding the current page.</returns>
	[Resources("SearchResults_PGMaxBeforeCurrent", "SearchResults_PG", "SearchResults_PGMaxBeforeCurrent_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public short MaxBeforeCurrent
	{
		get
		{
			return _MaxBeforeCurrent;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (value < 0)
			{
				throw new WebPartPageUserException(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_NumericMinValueError));
			}
			if (_MaxBeforeCurrent != value)
			{
				_MaxBeforeCurrent = value;
				m_bForceOnInit = true;
			}
		}
	}

	/// <summary>Gets or sets the maximum number of results that can be paged through following the current page.</summary>
	/// <returns>The maximum number of results that can be paged through following the current page.</returns>
	[Resources("SearchResults_PGMaxAfterCurrent", "SearchResults_PG", "SearchResults_PGMaxAfterCurrent_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public short MaxAfterCurrent
	{
		get
		{
			return _MaxAfterCurrent;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (value < 0)
			{
				throw new WebPartPageUserException(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_NumericMinValueError));
			}
			if (_MaxAfterCurrent != value)
			{
				_MaxAfterCurrent = value;
				m_bForceOnInit = true;
			}
		}
	}

	/// <summary>Gets or sets the previous label on the current page.</summary>
	/// <returns>The string containing the label text.</returns>
	[Resources("SearchResults_PGPreviousText", "SearchResults_PG", "SearchResults_PGPreviousText_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public string PreviousLabel
	{
		get
		{
			return _PreviousLabel;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (value != null && value.Length > 300)
			{
				throw new WebPartPageUserException(string.Format(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_ErrorChars), value.Length, (ushort)300));
			}
			if (value != _PreviousLabel)
			{
				if (value != null && value.Length != 0)
				{
					_PreviousLabel = value;
				}
				else
				{
					_PreviousLabel = null;
				}
				m_bForceOnInit = true;
			}
		}
	}

	/// <summary>Gets or sets the URL of the previous link on the current page.</summary>
	/// <returns>The string containing the label text.</returns>
	[Resources("SearchResults_PGPreviousLink", "SearchResults_PG", "SearchResults_PGPreviousLink_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public string PreviousLinkUrl
	{
		get
		{
			return _PreviousLinkUrl;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (value != null && value.Length != 0)
			{
				_PreviousLinkUrl = value;
			}
			else
			{
				_PreviousLinkUrl = null;
			}
			m_bForceOnInit = true;
		}
	}

	[Resources("SearchResults_PGPreviousRTLLink", "SearchResults_PG", "SearchResults_PGPreviousRTLLink_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public string PreviousLinkRTL
	{
		get
		{
			return _PreviousLinkRTL;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (value != null && value.Length != 0)
			{
				_PreviousLinkRTL = value;
			}
			else
			{
				_PreviousLinkRTL = null;
			}
			m_bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets the next label on the current page.</summary>
	/// <returns>The string containing the label text.</returns>
	[Resources("SearchResults_PGNextText", "SearchResults_PG", "SearchResults_PGNextText_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public string NextLabel
	{
		get
		{
			return _NextLabel;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (value != null && value.Length >= 300)
			{
				throw new WebPartPageUserException(string.Format(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_ErrorChars), value.Length, (ushort)500));
			}
			if (value != _NextLabel)
			{
				if (value != null && value.Length != 0)
				{
					_NextLabel = value;
				}
				else
				{
					_NextLabel = null;
				}
				m_bForceOnInit = true;
			}
		}
	}

	/// <summary>Gets or sets the URL of the next link on the current page.</summary>
	/// <returns>The string containing the URL.</returns>
	[Resources("SearchResults_PGNextLink", "SearchResults_PG", "SearchResults_PGNextLink_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public string NextLinkUrl
	{
		get
		{
			return _NextLinkUrl;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (value != null && value.Length != 0)
			{
				_NextLinkUrl = value;
			}
			else
			{
				_NextLinkUrl = null;
			}
			m_bForceOnInit = true;
		}
	}

	[Resources("SearchResults_PGNextRTLLink", "SearchResults_PG", "SearchResults_PGNextRTLLink_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public string NextLinkRTL
	{
		get
		{
			return _NextLinkRTL;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (value != null && value.Length != 0)
			{
				_NextLinkRTL = value;
			}
			else
			{
				_NextLinkRTL = null;
			}
			m_bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets a value that indicates whether the control displays error messages that are generated by the search page query.</summary>
	/// <returns>true if error messages are displayed; otherwise, false.</returns>
	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	public bool ShowMessages
	{
		get
		{
			return _showMessages;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			_showMessages = value;
			m_bForceOnInit = true;
		}
	}

	/// <summary>Gets or sets the query associated with the search results in the control.</summary>
	/// <returns>A value indicating the search page query associated with the results.</returns>
	[Resources("SearchResults_QueryId", "", "SearchResults_QueryId_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public QueryId QueryID
	{
		get
		{
			return _qryId;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (_qryId != value)
			{
				_qryId = value;
				m_bForceOnInit = true;
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.SearchPageWebPart" /> class.</summary>
	public SearchPagingWebPart()
	{
		if (Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.NeedCAS)
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.FullTrustPermissionSet.Assert();
		}
		m_error = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.CreateQueryUIErrorObject();
		m_isrtl = SiteInfo.IsUICultureRTL;
		if (SPContext.Current != null)
		{
			uiVersion = SPContext.Current.Web.UIVersion;
		}
	}

	/// <summary>Returns the localized name, category, and description of the specified resource.</summary>
	/// <returns>The string that specifies the localized <see cref="P:Microsoft.SharePoint.WebPartPages.ResourcesAttribute.Name" />, <see cref="P:Microsoft.SharePoint.WebPartPages.ResourcesAttribute.Category" />, and <see cref="P:Microsoft.SharePoint.WebPartPages.ResourcesAttribute.Description" /> property values of the resource as defined by the <see cref="T:Microsoft.SharePoint.WebPartPages.ResourcesAttribute" /> of the resource.</returns>
	/// <param name="strId">The string that specifies the identifier for the resource.</param>
	public override string LoadResource(string strId)
	{
		string stringByStringId = Microsoft.Office.Server.Search.StringResourceManager.GetStringByStringId(strId);
		if (stringByStringId != null)
		{
			return stringByStringId;
		}
		return base.LoadResource(strId);
	}

	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		EnsureChildControls();
		StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		HtmlTextWriter output = new HtmlTextWriter(stringWriter);
		RenderWebPart(output);
		return stringWriter.ToString();
	}

	protected override void OnInit(EventArgs e)
	{
		string name = Title + " OnInit";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			try
			{
				m_qdra = SharedQueryManager.GetInstance(Page, QueryID).QueryManager;
				Microsoft.Office.Server.Search.WebControls.KeywordQueryReader.GetInstance(Page, QueryID).ForwardPages = _MaxAfterCurrent;
				m_bForceOnInit = false;
				base.OnInit(e);
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
			{
				m_error.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, ShowMessages));
				m_bIsSrhdcError = true;
			}
			catch (Exception ex2)
			{
				m_error.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, ShowMessages));
			}
			if (m_qdra != null)
			{
				m_qdra.TraceLog.Report(this, "Paging::OnInit", DateTime.Now - now);
			}
		}
	}

	/// <summary>Returns the custom tool parts associated with the control.</summary>
	/// <returns>An array that contains the tool parts.</returns>
	public override ToolPart[] GetToolParts()
	{
		return new ToolPart[2]
		{
			new CustomPropertyToolPart(),
			new WebPartToolPart()
		};
	}

	protected override void OnLoad(EventArgs e)
	{
		string name = Title + " OnLoad";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			if (!m_bIsSrhdcError && m_qdra != null)
			{
				m_qdra.TraceLog.Report(this, "Paging::OnLoad", DateTime.Now - now);
			}
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		string name = Title + " OnPreRender";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			if (!m_bIsSrhdcError)
			{
				CssRegistration.Register("Themable/search.css");
				base.OnPreRender(e);
				if (m_qdra != null)
				{
					m_qdra.TraceLog.Report(this, "Paging::OnPreRender", DateTime.Now - now);
				}
			}
		}
	}

	protected override void RenderWebPart(HtmlTextWriter output)
	{
		string text = _PreviousLinkUrl;
		string text2 = _NextLinkUrl;
		if (m_isrtl)
		{
			text = _PreviousLinkRTL;
			text2 = _NextLinkRTL;
		}
		string name = Title + " RenderWebPart";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			if (SPContext.Current != null && SPContext.Current.IsDesignTime)
			{
				output.Write(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchPaging_StaticString_Text));
			}
			else
			{
				if (m_bIsSrhdcError && !_showMessages)
				{
					return;
				}
				if (m_error.IsFatal)
				{
					output.Write(m_error.ToHtmlString());
					return;
				}
				if (m_bForceOnInit)
				{
					output.Write("<span class=ms-descriptiontext>" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_RefreshPageToSeeChanges_Text)) + "</span>");
					return;
				}
				try
				{
					output.Write("<div id=\"SRP\" class=\"srch-WPBody \"> ");
					int num = 10;
					int num2 = 0;
					long num3 = 0L;
					int num4 = 0;
					Microsoft.Office.Server.Search.Query.FullResultLocationList fullResultLocationList = null;
					foreach (LocationList item in m_qdra)
					{
						if (item is Microsoft.Office.Server.Search.Query.FullResultLocationList)
						{
							fullResultLocationList = (Microsoft.Office.Server.Search.Query.FullResultLocationList)item;
							break;
						}
					}
					if (fullResultLocationList == null)
					{
						output.Write("</div>");
						return;
					}
					num = fullResultLocationList.ItemsPerPage;
					num2 = fullResultLocationList.StartItem;
					num4 = fullResultLocationList.ReturnedResults;
					num3 = ((fullResultLocationList.TotalResults != 0) ? fullResultLocationList.TotalResults : (num2 + num4 + ((num4 < num) ? (-1) : 0)));
					if (num4 < 1)
					{
						output.Write("</div>");
						return;
					}
					StringBuilder stringBuilder = new StringBuilder(1028);
					int num5 = 0;
					int num6 = num2 / num + 1;
					m_error.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, "currentPageNumber: " + num6);
					int num7 = ((num6 <= _MaxBeforeCurrent) ? 1 : (num6 - _MaxBeforeCurrent));
					m_error.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, "pageNumber: " + num7);
					if (num2 > 1)
					{
						int startAt = ((num2 <= num) ? 1 : (num2 - num));
						string urlWithStartAt = GetUrlWithStartAt(startAt);
						string locResourceString = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PGPrevPage_ToolTip);
						if (text != null && string.IsNullOrEmpty(_PreviousLabel))
						{
							stringBuilder.Append("<span class=\"srch-Page-img\"> <a id =\"SRP_PrevImg\" href =");
							stringBuilder.Append(SPHttpUtility.HtmlUrlAttributeEncode(urlWithStartAt));
							stringBuilder.Append("> <img border=\"0\" src = '");
							stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.HtmlUrlAttributeEncode(text));
							stringBuilder.Append("' title=\"");
							stringBuilder.Append(locResourceString);
							stringBuilder.Append("\"/> </a> </span>");
							if (uiVersion == 3)
							{
								stringBuilder.Append("&nbsp;");
							}
						}
						if (!string.IsNullOrEmpty(_PreviousLabel))
						{
							stringBuilder.Append("<span class=\"srch-Page-img\"> <a id =\"SRP_Prev\" href =\"");
							stringBuilder.Append(urlWithStartAt);
							stringBuilder.Append("\" title=\"");
							stringBuilder.Append(locResourceString);
							stringBuilder.Append("\">");
							stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.HtmlEncode(_PreviousLabel));
							stringBuilder.Append("</a> </span>");
							if (uiVersion == 3)
							{
								stringBuilder.Append("&nbsp;");
							}
						}
						startAt = (num7 - 1) * num + 1;
						while (num5 < _MaxBeforeCurrent && startAt < num2)
						{
							string value = string.Format(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PGPage_ToolTip), num7);
							urlWithStartAt = GetUrlWithStartAt(startAt);
							num5++;
							stringBuilder.Append("<a id=\"SRP_P");
							stringBuilder.Append(Convert.ToString(num7));
							stringBuilder.Append("\" href =\"");
							stringBuilder.Append(SPHttpUtility.HtmlUrlAttributeEncode(urlWithStartAt));
							stringBuilder.Append("\" title=\"");
							stringBuilder.Append(value);
							stringBuilder.Append("\">");
							stringBuilder.Append(Convert.ToString(num7));
							stringBuilder.Append("</a>");
							if (uiVersion == 3)
							{
								stringBuilder.Append("&nbsp;");
							}
							startAt += num;
							num7++;
						}
					}
					if (num5 > 0)
					{
						num5++;
						stringBuilder.Append("<strong>");
						stringBuilder.Append(Convert.ToString(num7));
						stringBuilder.Append("</strong>");
						if (uiVersion == 3)
						{
							stringBuilder.Append("&nbsp;");
						}
						num7++;
					}
					int num8 = ((num4 > num) ? num : num4);
					m_error.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, "resultCountForPaging: " + num8);
					m_error.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, "TotalResults: " + num3);
					m_error.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, "ResultsReturned: " + num4);
					m_error.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, "ResultsRequested: " + num);
					if (num3 > num2 + num8 - 1)
					{
						if (_MaxAfterCurrent > 0 && num5 == 0)
						{
							num5++;
							stringBuilder.Append("<strong>");
							stringBuilder.Append(Convert.ToString(num7++));
							stringBuilder.Append("</strong>");
							if (uiVersion == 3)
							{
								stringBuilder.Append("&nbsp;");
							}
						}
						int num9 = (num7 - 1) * num + 1;
						m_error.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, "nextStartAt: " + num9);
						string text3 = null;
						int num10 = 0;
						while (num10 < _MaxAfterCurrent && num9 <= num3)
						{
							string value2 = string.Format(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PGPage_ToolTip), num7);
							text3 = GetUrlWithStartAt(num9);
							num10++;
							stringBuilder.Append("<a id=\"SRP_P");
							stringBuilder.Append(Convert.ToString(num7));
							stringBuilder.Append("\" href =\"");
							stringBuilder.Append(SPHttpUtility.HtmlUrlAttributeEncode(text3));
							stringBuilder.Append("\" title=\"");
							stringBuilder.Append(value2);
							stringBuilder.Append("\">");
							stringBuilder.Append(Convert.ToString(num7++));
							stringBuilder.Append("</a>");
							if (uiVersion == 3)
							{
								stringBuilder.Append("&nbsp;");
							}
							num9 += num;
						}
						string locResourceString2 = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_PGNextPage_ToolTip);
						num9 = num2 + num;
						text3 = GetUrlWithStartAt(num9);
						if (!string.IsNullOrEmpty(_NextLabel))
						{
							stringBuilder.Append("<span class=\"srch-Page-img\"> <a id=\"SRP_Next\" href =\"");
							stringBuilder.Append(SPHttpUtility.HtmlUrlAttributeEncode(text3));
							stringBuilder.Append("\" title=\"");
							stringBuilder.Append(locResourceString2);
							stringBuilder.Append("\">");
							stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.HtmlEncode(_NextLabel));
							stringBuilder.Append("</a> </span>");
							if (uiVersion == 3)
							{
								stringBuilder.Append("&nbsp;");
							}
						}
						else if (text2 != null)
						{
							stringBuilder.Append("<span class=\"srch-Page-img\"> <a id=\"SRP_NextImg\" href =");
							stringBuilder.Append(text3);
							stringBuilder.Append("> <img border=\"0\" src = '");
							stringBuilder.Append(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.HtmlUrlAttributeEncode(text2));
							stringBuilder.Append("' title=\"");
							stringBuilder.Append(locResourceString2);
							stringBuilder.Append("\"/> </a> </span>");
							if (uiVersion == 3)
							{
								stringBuilder.Append("&nbsp;");
							}
						}
					}
					if (stringBuilder.Length > 0)
					{
						output.Write("<div class=\"srch-Page srch-Page-bg\" accesskey=\"W\" >");
						output.Write(stringBuilder.ToString());
						output.Write("</div>");
					}
					output.Write("</div>");
				}
				catch (Microsoft.Office.Server.Search.WebControls.SrhdcNoKeywordException)
				{
				}
				catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex2)
				{
					m_error.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, ShowMessages));
					m_bIsSrhdcError = true;
					if (_showMessages)
					{
						output.Write(m_error.ToHtmlString());
					}
					return;
				}
				catch (Exception ex3)
				{
					m_error.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex3, ShowMessages));
					output.Write(m_error.ToHtmlString());
					return;
				}
				output.Write(m_error.ToHtmlString());
				if (m_qdra != null)
				{
					m_qdra.TraceLog.Report(this, "Paging::Render", DateTime.Now - now);
				}
			}
		}
	}

	private string GetUrlWithStartAt(int startAt)
	{
		string rawUrl = Page.Request.RawUrl;
		Microsoft.Office.Server.Search.WebControls.IUrlBuilder urlBuilder = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.CreateUrlBuilder(rawUrl.Split('?')[0]);
		urlBuilder.CopyAllParams();
		urlBuilder.RemoveParam(Microsoft.Office.Server.Search.WebControls.SearchWPCommon.m_csQIStartAtArr[(int)_qryId]);
		if (_qryId == QueryId.Query1)
		{
			urlBuilder.RemoveParam("start");
		}
		urlBuilder.SetParam(Microsoft.Office.Server.Search.WebControls.SearchWPCommon.m_csQIStartAtArr[(int)_qryId], Convert.ToString(startAt));
		return urlBuilder.URL;
	}

	protected override bool RequiresWebPartClientScript()
	{
		return false;
	}
}

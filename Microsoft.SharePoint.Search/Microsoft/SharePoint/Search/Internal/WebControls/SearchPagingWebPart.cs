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
using Microsoft.SharePoint.Search.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Search.Internal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ComVisible(false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:SearchPagingWebPart")]
public sealed class SearchPagingWebPart : WebPart, IDesignTimeHtmlProvider
{
	private const string defaultPreviousLinkUrl = "/_layouts/images/prev.png";

	private const string defaultNextLinkUrl = "/_layouts/images/next.png";

	private const string RTLDirectionKey = "RTL";

	private SearchResultHiddenObject m_srho;

	private IQueryUIError m_error;

	private bool m_bForceOnInit = true;

	private bool m_bIsSrhdcError;

	private int uiVersion = 4;

	private bool m_isrtl;

	private short _MaxBeforeCurrent = 5;

	private short _MaxAfterCurrent = 4;

	private string _PreviousLabel;

	private string _PreviousLinkUrl;

	private string _PreviousLinkRTL = "/_layouts/images/next.png";

	private string _NextLabel;

	private string _NextLinkUrl;

	private string _NextLinkRTL = "/_layouts/images/prev.png";

	private bool _showMessages;

	private QueryId _qryId;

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
			WebPartPlatform.Current.DemandPermission();
			if (value < 0)
			{
				throw new WebPartPageUserException(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchBox_NumericMinValueError));
			}
			if (_MaxBeforeCurrent != value)
			{
				_MaxBeforeCurrent = value;
				m_bForceOnInit = true;
			}
		}
	}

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
			WebPartPlatform.Current.DemandPermission();
			if (value < 0)
			{
				throw new WebPartPageUserException(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchBox_NumericMinValueError));
			}
			if (_MaxAfterCurrent != value)
			{
				_MaxAfterCurrent = value;
				m_bForceOnInit = true;
			}
		}
	}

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
			WebPartPlatform.Current.DemandPermission();
			if (value != null && value.Length > 300)
			{
				throw new WebPartPageUserException(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchBox_ErrorChars), value.Length, (ushort)300));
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
			WebPartPlatform.Current.DemandPermission();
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
			WebPartPlatform.Current.DemandPermission();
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
			WebPartPlatform.Current.DemandPermission();
			if (value != null && value.Length >= 300)
			{
				throw new WebPartPageUserException(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchBox_ErrorChars), value.Length, (ushort)500));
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
			WebPartPlatform.Current.DemandPermission();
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
			WebPartPlatform.Current.DemandPermission();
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
			WebPartPlatform.Current.DemandPermission();
			_showMessages = value;
			m_bForceOnInit = true;
		}
	}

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
			WebPartPlatform.Current.DemandPermission();
			if (_qryId != value)
			{
				_qryId = value;
				m_bForceOnInit = true;
			}
		}
	}

	public SearchPagingWebPart()
	{
		AllowConnect = false;
		if (WebPartPlatform.Current.NeedCAS)
		{
			WebPartPlatform.Current.DemandPermission();
			WebPartPlatform.Current.FullTrustPermissionSet.Assert();
		}
		_PreviousLinkUrl = "/_layouts/images/prev.png";
		_NextLinkUrl = "/_layouts/images/next.png";
		string locResourceString = WebPartPlatform.Current.GetLocResourceString(LocStringId.DirectionOfThisLanguage);
		if (locResourceString.Equals("RTL", StringComparison.OrdinalIgnoreCase))
		{
			m_isrtl = true;
		}
		m_error = WebPartPlatform.Current.CreateQueryUIErrorObject();
	}

	public override string LoadResource(string strId)
	{
		string stringByStringId = StringResourceManager.GetStringByStringId(strId);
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
		try
		{
			m_srho = SearchResultHiddenObject.GetSRHDC(this, QueryID);
			m_srho.ApplicationName = WebPartPlatform.Current.ApplicationName;
			m_srho.ForwardPages = _MaxAfterCurrent;
			m_bForceOnInit = false;
		}
		catch (SrhdcException ex)
		{
			m_error.AddMessage(ErrorLevel.Fatal, ex.Message);
			m_bIsSrhdcError = true;
		}
		catch (Exception ex2)
		{
			m_error.AddMessage(ErrorLevel.Fatal, ex2.ToString());
		}
		base.OnInit(e);
	}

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
		if (!m_bIsSrhdcError && Page.IsPostBack && !m_srho.IsFullTextQuerySetFromForm && ViewState["ASB_SRCHQ"] != null)
		{
			m_srho.FullTextQuery = (string)ViewState["ASB_SRCHQ"];
			m_bForceOnInit = true;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (!m_bIsSrhdcError)
		{
			SPContext current = SPContext.Current;
			if (current != null)
			{
				uiVersion = current.Web.UIVersion;
			}
			if (m_bForceOnInit)
			{
				m_srho.ForceRerun();
				m_bForceOnInit = false;
			}
			string script = "\r\n            <script type=\"text/javascript\">\r\n            /*<![CDATA[*/\r\n\r\n                function PostToUrl(url)\r\n                {\r\n                    if(url == null || url.length <=0)\r\n                        return;\r\n                    var F=document.forms[0];\r\n                    F.action = url;\r\n                    F.method = 'post';\r\n                    F.onsubmit=function(){};\r\n                    F.submit();\r\n                }\r\n            /*]]>*/\r\n            </script>\r\n";
			Page.ClientScript.RegisterClientScriptBlock(GetType(), "__SRCH__PAGING_SCRIPTS__", script);
			if (!string.IsNullOrEmpty(m_srho.FullTextQuery))
			{
				ViewState["ASB_SRCHQ"] = m_srho.FullTextQuery;
			}
			base.OnPreRender(e);
		}
	}

	protected override void RenderWebPart(HtmlTextWriter output)
	{
		if (SPContext.Current != null && SPContext.Current.IsDesignTime)
		{
			output.Write(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchPaging_StaticString_Text));
			return;
		}
		string text = _PreviousLinkUrl;
		string text2 = _NextLinkUrl;
		if (m_isrtl)
		{
			text = _PreviousLinkRTL;
			text2 = _NextLinkRTL;
		}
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
			output.Write("<span class=ms-descriptiontext>" + WebPartPlatform.Current.HtmlEncode("Refresh the page to see the latest changes.") + "</span>");
			return;
		}
		try
		{
			output.Write("<div id=\"SRP\" class=\"srch-WPBody \"> ");
			if (m_srho.ResultsReturned == 0)
			{
				output.Write("</div>");
				return;
			}
			StringBuilder stringBuilder = new StringBuilder(1028);
			int num = 0;
			int num2 = m_srho.StartAt / m_srho.ResultsRequested + 1;
			m_error.AddMessage(ErrorLevel.Info, "currentPageNumber: " + num2);
			int num3 = ((num2 <= _MaxBeforeCurrent) ? 1 : (num2 - _MaxBeforeCurrent));
			m_error.AddMessage(ErrorLevel.Info, "pageNumber: " + num3);
			if (m_srho.StartAt > 1)
			{
				int startAt = ((m_srho.StartAt <= m_srho.ResultsRequested) ? 1 : (m_srho.StartAt - m_srho.ResultsRequested));
				string value = "javascript:PostToUrl('" + SPHttpUtility.EcmaScriptStringLiteralEncode(GetUrlWithStartAt(startAt)) + "');";
				string locResourceString = WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_PGPrevPage_ToolTip);
				if (!string.IsNullOrEmpty(_PreviousLabel))
				{
					stringBuilder.Append("<span class=\"srch-Page-img\"> <a id =\"SRP_PrevImg\" href =");
					stringBuilder.Append(value);
					stringBuilder.Append("\" title=\"");
					stringBuilder.Append(locResourceString);
					stringBuilder.Append("\">");
					stringBuilder.Append(WebPartPlatform.Current.HtmlEncode(_PreviousLabel));
					stringBuilder.Append("</a> </span>");
					if (uiVersion == 3)
					{
						stringBuilder.Append("&nbsp;");
					}
				}
				else if (text != null)
				{
					stringBuilder.Append("<span class=\"srch-Page-img\"> <a id =\"SRP_PrevImg\" href =");
					stringBuilder.Append(value);
					stringBuilder.Append("> <img border=\"0\" src = '");
					stringBuilder.Append(WebPartPlatform.Current.HtmlUrlAttributeEncode(text));
					stringBuilder.Append("' title=\"");
					stringBuilder.Append(locResourceString);
					stringBuilder.Append("\"/> </a> </span>");
					if (uiVersion == 3)
					{
						stringBuilder.Append("&nbsp;");
					}
				}
				startAt = (num3 - 1) * m_srho.ResultsRequested + 1;
				while (num < _MaxBeforeCurrent && startAt < m_srho.StartAt)
				{
					string value2 = string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_PGPage_ToolTip), num3);
					value = "javascript:PostToUrl('" + SPHttpUtility.EcmaScriptStringLiteralEncode(GetUrlWithStartAt(startAt)) + "');";
					num++;
					stringBuilder.Append("<a id=\"SRP_P");
					stringBuilder.Append(Convert.ToString(num3));
					stringBuilder.Append("\" href =\"");
					stringBuilder.Append(value);
					stringBuilder.Append("\" title=\"");
					stringBuilder.Append(value2);
					stringBuilder.Append("\">");
					stringBuilder.Append(Convert.ToString(num3));
					stringBuilder.Append("</a>");
					if (uiVersion == 3)
					{
						stringBuilder.Append("&nbsp;");
					}
					startAt += m_srho.ResultsRequested;
					num3++;
				}
			}
			if (num > 0)
			{
				num++;
				stringBuilder.Append("<strong>");
				stringBuilder.Append(Convert.ToString(num3));
				stringBuilder.Append("</strong>");
				if (uiVersion == 3)
				{
					stringBuilder.Append("&nbsp;");
				}
				num3++;
			}
			int num4 = ((m_srho.ResultsReturned > m_srho.ResultsRequested) ? m_srho.ResultsRequested : m_srho.ResultsReturned);
			m_error.AddMessage(ErrorLevel.Info, "resultCountForPaging: " + num4);
			m_error.AddMessage(ErrorLevel.Info, "TotalResults: " + m_srho.TotalResults);
			m_error.AddMessage(ErrorLevel.Info, "ResultsReturned: " + m_srho.ResultsReturned);
			m_error.AddMessage(ErrorLevel.Info, "ResultsRequested: " + m_srho.ResultsRequested);
			if (m_srho.TotalResults > m_srho.StartAt + num4 - 1)
			{
				if (_MaxAfterCurrent > 0 && num == 0)
				{
					num++;
					stringBuilder.Append("<strong>");
					stringBuilder.Append(Convert.ToString(num3++));
					stringBuilder.Append("</strong>");
					if (uiVersion == 3)
					{
						stringBuilder.Append("&nbsp;");
					}
				}
				int num5 = (num3 - 1) * m_srho.ResultsRequested + 1;
				m_error.AddMessage(ErrorLevel.Info, "nextStartAt: " + num5);
				string text3 = null;
				int num6 = 0;
				while (num6 < _MaxAfterCurrent && num5 <= m_srho.TotalResults)
				{
					string value3 = string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_PGPage_ToolTip), num3);
					text3 = "javascript:PostToUrl('" + SPHttpUtility.EcmaScriptStringLiteralEncode(GetUrlWithStartAt(num5)) + "');";
					num6++;
					stringBuilder.Append("<a id=\"SRP_P");
					stringBuilder.Append(Convert.ToString(num3));
					stringBuilder.Append("\" href =\"");
					stringBuilder.Append(text3);
					stringBuilder.Append("\" title=\"");
					stringBuilder.Append(value3);
					stringBuilder.Append("\">");
					stringBuilder.Append(Convert.ToString(num3++));
					stringBuilder.Append("</a>");
					if (uiVersion == 3)
					{
						stringBuilder.Append("&nbsp;");
					}
					num5 += m_srho.ResultsRequested;
				}
				string locResourceString2 = WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_PGNextPage_ToolTip);
				num5 = m_srho.StartAt + m_srho.ResultsRequested;
				text3 = "javascript:PostToUrl('" + SPHttpUtility.EcmaScriptStringLiteralEncode(GetUrlWithStartAt(num5)) + "');";
				if (!string.IsNullOrEmpty(_NextLabel))
				{
					stringBuilder.Append("<span class=\"srch-Page-img\"> <a id =\"SRP_PrevImg\" href =");
					stringBuilder.Append(text3);
					stringBuilder.Append("\" title=\"");
					stringBuilder.Append(locResourceString2);
					stringBuilder.Append("\">");
					stringBuilder.Append(WebPartPlatform.Current.HtmlEncode(_NextLabel));
					stringBuilder.Append("</a> </span>");
					if (uiVersion == 3)
					{
						stringBuilder.Append("&nbsp;");
					}
				}
				else if (text2 != null)
				{
					stringBuilder.Append("<span class=\"srch-Page-img\"> <a id =\"SRP_PrevImg\" href =");
					stringBuilder.Append(text3);
					stringBuilder.Append("> <img border=\"0\" src = '");
					stringBuilder.Append(WebPartPlatform.Current.HtmlUrlAttributeEncode(text2));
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
				output.Write("<div class=\"srch-Page srch-Page-bg\" >");
				output.Write(stringBuilder.ToString());
				output.Write("</div>");
			}
			output.Write("</div>");
		}
		catch (SrhdcNoKeywordException)
		{
		}
		catch (SrhdcException ex2)
		{
			m_error.AddMessage(ErrorLevel.Fatal, ex2.Message);
			m_bIsSrhdcError = true;
			if (_showMessages)
			{
				output.Write(m_error.ToHtmlString());
			}
			return;
		}
		catch (Exception ex3)
		{
			m_error.AddMessage(ErrorLevel.Fatal, ex3.ToString());
			output.Write(m_error.ToHtmlString());
			return;
		}
		output.Write(m_error.ToHtmlString());
	}

	private string GetUrlWithStartAt(int startAt)
	{
		string rawUrl = Page.Request.RawUrl;
		IUrlBuilder urlBuilder = WebPartPlatform.Current.CreateUrlBuilder(rawUrl.Split('?')[0]);
		urlBuilder.CopyAllParams();
		urlBuilder.RemoveParam(SearchWPCommon.m_csQIStartAtArr[(int)_qryId]);
		if (_qryId == QueryId.Query1)
		{
			urlBuilder.RemoveParam("start");
		}
		urlBuilder.SetParam(SearchWPCommon.m_csQIStartAtArr[(int)_qryId], Convert.ToString(startAt));
		return urlBuilder.URL;
	}
}

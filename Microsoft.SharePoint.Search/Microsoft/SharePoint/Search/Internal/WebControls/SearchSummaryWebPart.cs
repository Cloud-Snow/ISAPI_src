using System;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Xml.Serialization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Search.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Search.Internal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ComVisible(false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:SearchSummaryWebPart")]
public sealed class SearchSummaryWebPart : WebPart, IDesignTimeHtmlProvider
{
	private string m_strKeywords;

	private string m_strScopes;

	private string m_strContextualScope;

	private string m_strScopeToolTip;

	private string m_strContextualScopeUrl;

	private SearchResultHiddenObject m_srho;

	private IQueryUIError m_error;

	private bool m_bIsSrhdcError;

	private bool m_bForceOnInit = true;

	private static string s_suggestionBegin = "<suggestion>";

	private static string s_suggestionEnd = "</suggestion>";

	private static string s_highlightBegin = "<b>";

	private static string s_highlightEnd = "</b>";

	private static char[] s_split = new char[1] { '?' };

	private SearchSummaryMode _mode = SearchSummaryMode.Extended;

	private bool _showMessages;

	private QueryId _qryId;

	[Resources("SearchResults_DisplayMode", "SearchResults_QuerSummary", "SearchResults_DisplayMode_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public SearchSummaryMode Mode
	{
		get
		{
			return _mode;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_mode = value;
			m_bForceOnInit = true;
		}
	}

	[Resources("SearchResults_ShowMessages", "", "SearchResults_ShowMessages_ToolTip")]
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
			_qryId = value;
			m_bForceOnInit = true;
		}
	}

	private SPFarm Farm => SPFarm.Local;

	public SearchSummaryWebPart()
	{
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
		if (!base.DesignMode)
		{
			if (Page.Request.QueryString[SearchWPCommon.m_csQIContextualScopeArr[(int)_qryId]] != null)
			{
				m_strContextualScope = Page.Request.QueryString[SearchWPCommon.m_csQIContextualScopeArr[(int)_qryId]];
			}
			else if (_qryId == QueryId.Query1 && Page.Request.QueryString["cs"] != null)
			{
				m_strContextualScope = Page.Request.QueryString["cs"];
			}
			if (Page.Request.QueryString[SearchWPCommon.m_csQIRealScopeNameArr[(int)_qryId]] != null)
			{
				m_strScopeToolTip = Page.Request.QueryString[SearchWPCommon.m_csQIRealScopeNameArr[(int)_qryId]];
			}
			else if (_qryId == QueryId.Query1 && Page.Request.QueryString["rs"] != null)
			{
				m_strScopeToolTip = Page.Request.QueryString["rs"];
			}
			if (Page.Request.QueryString[SearchWPCommon.m_csQIContextualScopeUrlArr[(int)_qryId]] != null)
			{
				m_strContextualScopeUrl = Page.Request.QueryString[SearchWPCommon.m_csQIContextualScopeUrlArr[(int)_qryId]];
			}
			else if (_qryId == QueryId.Query1 && Page.Request.QueryString["u"] != null)
			{
				m_strContextualScopeUrl = Page.Request.QueryString["u"];
			}
			try
			{
				m_srho = SearchResultHiddenObject.GetSRHDC(this, QueryID);
				if (Mode == SearchSummaryMode.Compact)
				{
					if (_qryId == QueryId.Query1 && Page.Request.QueryString["k"] != null)
					{
						m_strKeywords = Page.Request.QueryString["k"];
						if (Page.Request.QueryString["a"] != null)
						{
							m_strKeywords = m_strKeywords + " " + Page.Request.QueryString["a"];
						}
					}
					if (Page.Request.QueryString[SearchWPCommon.m_csQIScopesArr[(int)_qryId]] != null)
					{
						m_strScopes = Page.Request.QueryString[SearchWPCommon.m_csQIScopesArr[(int)_qryId]];
					}
					else if (_qryId == QueryId.Query1 && Page.Request.QueryString["s"] != null)
					{
						m_strScopes = Page.Request.QueryString["s"];
					}
				}
				m_srho.ApplicationName = WebPartPlatform.Current.ApplicationName;
				m_bForceOnInit = false;
			}
			catch (SrhdcException ex)
			{
				m_error.AddMessage(ErrorLevel.Fatal, ex.Message);
				m_bIsSrhdcError = true;
			}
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

	protected override void OnPreRender(EventArgs e)
	{
		if (!m_bIsSrhdcError)
		{
			if (m_bForceOnInit)
			{
				m_srho.ForceRerun();
				m_bForceOnInit = false;
			}
			base.OnPreRender(e);
		}
	}

	protected override void RenderWebPart(HtmlTextWriter output)
	{
		if (SPContext.Current != null && SPContext.Current.IsDesignTime)
		{
			output.Write(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchSummary_StaticString_Text));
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
			if (!m_bForceOnInit)
			{
				try
				{
					output.Write("<div id=\"SRSUM\" class=\"srch-WPBody \" > <div class=\"srch-Summary\">");
					StringBuilder stringBuilder = null;
					if (m_srho.ResultsReturned == 0)
					{
						stringBuilder = new StringBuilder(128);
						GetSuggestion(stringBuilder);
					}
					else if (Mode == SearchSummaryMode.Compact)
					{
						stringBuilder = new StringBuilder(1024);
						string arg = null;
						string text = null;
						if (_qryId != QueryId.Query1)
						{
							m_strKeywords = m_srho.KeywordQuery;
						}
						if (m_strContextualScope != null && m_strContextualScope.Length != 0)
						{
							if (stringBuilder.Length != 0)
							{
								stringBuilder.Append(",&nbsp;");
							}
							stringBuilder.Append("<span title=\"");
							stringBuilder.Append(WebPartPlatform.Current.HtmlAttributeEncode(m_strContextualScope + " - " + m_strScopeToolTip));
							stringBuilder.Append("\"><b>");
							stringBuilder.Append(WebPartPlatform.Current.HtmlEncode(m_strContextualScope));
							stringBuilder.Append("</b></span>");
						}
						if (stringBuilder.Length > 0)
						{
							arg = stringBuilder.ToString();
						}
						stringBuilder.Length = 0;
						stringBuilder.Append("<b>");
						stringBuilder.Append(WebPartPlatform.Current.HtmlEncode(m_strKeywords));
						stringBuilder.Append("</b>");
						text = stringBuilder.ToString();
						stringBuilder.Length = 0;
						stringBuilder.AppendFormat(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_QSCompact_Text), arg, text);
						GetSuggestion(stringBuilder);
					}
					else if (Mode == SearchSummaryMode.Extended)
					{
						stringBuilder = new StringBuilder(1024);
						GetSuggestion(stringBuilder);
					}
					if (stringBuilder != null && stringBuilder.Length > 0)
					{
						output.Write(stringBuilder.ToString());
					}
					output.Write("</div></div>");
					return;
				}
				catch (SrhdcNoKeywordException)
				{
					return;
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
			}
			output.Write("<span class=ms-descriptiontext>" + WebPartPlatform.Current.HtmlEncode("Refresh the page to see the latest changes.") + "</span>");
		}
	}

	private bool GetSuggestion(StringBuilder sb)
	{
		string didYouMean = m_srho.DidYouMean;
		StringBuilder stringBuilder = new StringBuilder();
		if (!string.IsNullOrEmpty(didYouMean))
		{
			stringBuilder.Append("<a id=\"SRSUM_DYM\" href=");
			IUrlBuilder urlBuilder = WebPartPlatform.Current.CreateUrlBuilder(Page.Request.RawUrl.Split(s_split)[0]);
			urlBuilder.CopyAllParams();
			urlBuilder.RemoveParam("k");
			string text = didYouMean.Replace(s_suggestionBegin, string.Empty);
			text = text.Replace(s_suggestionEnd, string.Empty);
			urlBuilder.SetParam("k", text);
			stringBuilder.Append(urlBuilder.URL);
			stringBuilder.Append(" title=\"");
			stringBuilder.Append(SPHttpUtility.HtmlEncode(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_QSDidYouMeanToolTip), text)));
			stringBuilder.Append("\" >");
			text = didYouMean.Replace(s_suggestionBegin, s_highlightBegin);
			text = text.Replace(s_suggestionEnd, s_highlightEnd);
			stringBuilder.Append(SPHttpUtility.HtmlEncode(text));
			stringBuilder.Append("</a>");
			sb.Append(string.Format(SPHttpUtility.HtmlEncode(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_QSDidYouMean)), stringBuilder.ToString()));
			return true;
		}
		return false;
	}
}

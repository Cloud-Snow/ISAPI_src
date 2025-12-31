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
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Search.Internal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ComVisible(false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:SearchStatsWebPart")]
public sealed class SearchStatsWebPart : WebPart, IDesignTimeHtmlProvider
{
	private const string RTLDirectionKey = "RTL";

	private SearchResultHiddenObject m_srho;

	private IQueryUIError m_error;

	private bool m_bForceOnInit = true;

	private bool m_bIsSrhdcError;

	private DateTime m_dtTimeStart;

	private bool m_isrtl;

	private StatsMode _mode;

	private bool _displayNumberOfPages = true;

	private bool _displayTotalResults = true;

	private bool _displayTime = true;

	private bool _showMessages;

	private QueryId _qryId;

	[Resources("SearchResults_STDisplayMode", "SearchResults_ST", "SearchResults_STDisplayMode_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public StatsMode Mode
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

	[Resources("SearchResults_STNumberPages", "SearchResults_ST", "SearchResults_STNumberPages_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public bool DisplayNumberOfPages
	{
		get
		{
			return _displayNumberOfPages;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_displayNumberOfPages = value;
			m_bForceOnInit = true;
		}
	}

	[Resources("SearchResults_STNumberResults", "SearchResults_ST", "SearchResults_STNumberResults_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public bool DisplayTotalResults
	{
		get
		{
			return _displayTotalResults;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_displayTotalResults = value;
			m_bForceOnInit = true;
		}
	}

	[Resources("SearchResults_STResponseTime", "SearchResults_ST", "SearchResults_STResponseTime_ToolTip")]
	[WebPartStorage(Storage.Shared)]
	public bool DisplayResponseTime
	{
		get
		{
			return _displayTime;
		}
		set
		{
			WebPartPlatform.Current.DemandPermission();
			_displayTime = value;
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
			_qryId = value;
			m_bForceOnInit = true;
		}
	}

	public SearchStatsWebPart()
	{
		m_error = WebPartPlatform.Current.CreateQueryUIErrorObject();
		m_dtTimeStart = DateTime.Now;
		string locResourceString = WebPartPlatform.Current.GetLocResourceString(LocStringId.DirectionOfThisLanguage);
		if (locResourceString.Equals("RTL", StringComparison.OrdinalIgnoreCase))
		{
			m_isrtl = true;
		}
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
			m_srho.NeedStats = true;
			m_srho.ApplicationName = WebPartPlatform.Current.ApplicationName;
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
			output.Write(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchStats_StaticString_Text));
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
					output.Write("<div id=\"SRST\" class=\"srch-WPBody\"> ");
					if (m_srho.ResultsReturned == 0)
					{
						output.Write("</div>");
					}
					else
					{
						string arg = null;
						string text = null;
						int startAt = m_srho.StartAt;
						long totalResults = m_srho.TotalResults;
						long num = startAt + m_srho.ResultsRequested * m_srho.ForwardPages;
						int num2 = ((m_srho.ResultsReturned > m_srho.ResultsRequested) ? m_srho.ResultsRequested : m_srho.ResultsReturned);
						int num3 = m_srho.StartAt + num2 - 1;
						if (DisplayNumberOfPages)
						{
							arg = ((!m_isrtl) ? ("<b>" + WebPartPlatform.Current.HtmlEncode(startAt + "-" + num3) + "</b>") : ("<b>" + WebPartPlatform.Current.HtmlEncode(num3 + "-" + startAt) + "</b>"));
						}
						if (DisplayTotalResults)
						{
							CultureInfo cultureInfo = (CultureInfo)WebPartPlatform.Current.SiteCulture.Clone();
							cultureInfo.NumberFormat.NumberDecimalDigits = 0;
							text = WebPartPlatform.Current.HtmlEncode(string.Format(cultureInfo, "{0:N}", new object[1] { totalResults }));
						}
						StringBuilder stringBuilder = new StringBuilder(1028);
						if (DisplayNumberOfPages && DisplayTotalResults)
						{
							if (m_srho.TotalResults > num)
							{
								if (startAt == num3)
								{
									stringBuilder.Append(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_STDefault1), arg, text));
								}
								else
								{
									stringBuilder.Append(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_STDefault), arg, text));
								}
							}
							else if (startAt == num3)
							{
								stringBuilder.Append(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_STDefaultExact1), arg, text));
							}
							else
							{
								stringBuilder.Append(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_STDefaultExact), arg, text));
							}
						}
						else if (DisplayNumberOfPages)
						{
							if (startAt == num3)
							{
								stringBuilder.Append(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_STResults1), arg));
							}
							else
							{
								stringBuilder.Append(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_STResults), arg));
							}
						}
						else if (DisplayNumberOfPages)
						{
							stringBuilder.Append(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_STResults), arg));
						}
						else if (DisplayTotalResults)
						{
							stringBuilder.Append(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_STTotal), text));
						}
						if (DisplayResponseTime)
						{
							if (Mode == StatsMode.TwoLine && (DisplayNumberOfPages || DisplayTotalResults))
							{
								stringBuilder.Append("<br>");
							}
							else if (Mode == StatsMode.OneLine && (DisplayNumberOfPages || DisplayTotalResults))
							{
								stringBuilder.Append("&nbsp;");
							}
							DateTime now = DateTime.Now;
							TimeSpan timeSpan = now - m_dtTimeStart;
							string arg2 = WebPartPlatform.Current.HtmlEncode($"{timeSpan.TotalSeconds:0.00}");
							stringBuilder.Append(string.Format(WebPartPlatform.Current.GetLocResourceString(LocStringId.SearchResults_STTime), arg2));
						}
						if (stringBuilder.Length > 0)
						{
							output.Write("<div class=\"srch-stats\" >");
							output.Write(stringBuilder.ToString());
							output.Write("</div>");
						}
						output.Write("</div>");
					}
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
}

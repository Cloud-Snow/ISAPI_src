using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class RssButton : Control
{
	protected string m_strFeedTitle;

	protected string m_strFeedLink;

	protected string m_strListName = SPUtility.GetLocalizedString("$Resources:cmscore,PagesListDisplayName;", null, checked((uint)CultureInfo.CurrentUICulture.LCID));

	protected string m_strWebUrl;

	public string ListName
	{
		get
		{
			return m_strListName;
		}
		set
		{
			m_strListName = value;
		}
	}

	public string FeedTitle
	{
		get
		{
			return m_strFeedTitle;
		}
		set
		{
			m_strFeedTitle = value;
		}
	}

	public string FeedLink
	{
		get
		{
			return m_strFeedLink;
		}
		set
		{
			m_strFeedLink = value;
		}
	}

	public string WebUrl
	{
		get
		{
			return m_strWebUrl;
		}
		set
		{
			m_strWebUrl = value;
		}
	}

	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	protected override void Render(HtmlTextWriter output)
	{
		try
		{
			SPWeb sPWeb = SPControl.GetContextWeb(Context);
			if (!string.IsNullOrEmpty(m_strWebUrl))
			{
				sPWeb = sPWeb.Site.OpenWeb(m_strWebUrl);
				if (sPWeb == null)
				{
					sPWeb = SPControl.GetContextWeb(Context);
				}
			}
			if (sPWeb == null || !sPWeb.Site.SyndicationEnabled || !sPWeb.SyndicationEnabled)
			{
				return;
			}
			SPList sPList = null;
			Guid empty = Guid.Empty;
			SPContext current = SPContext.Current;
			if (!string.IsNullOrEmpty(m_strListName))
			{
				sPList = sPWeb.Lists[m_strListName];
				empty = sPList.ID;
			}
			else
			{
				empty = current.ListId;
			}
			if (!(Guid.Empty != empty))
			{
				return;
			}
			sPList = sPWeb.Lists[empty];
			string text = "/_layouts/images/newsrss.gif";
			string urlToEncode = StringUtils.ConcatUrls(sPWeb.ServerRelativeUrl, "_layouts/listfeed.aspx");
			if (!string.IsNullOrEmpty(m_strFeedLink))
			{
				urlToEncode = m_strFeedLink;
			}
			else
			{
				if (!sPList.EnableSyndication)
				{
					return;
				}
				if (!string.IsNullOrEmpty(m_strWebUrl))
				{
					urlToEncode = m_strWebUrl + "/_layouts/listfeed.aspx";
				}
			}
			output.Write("<a href=\"");
			output.Write(SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(urlToEncode, allowHashParameter: true, encodeUnicodeCharacters: true)));
			output.Write("?List=");
			output.Write(SPHttpUtility.UrlKeyValueEncode(empty.ToString()));
			output.WriteLine("\"> <img src=\"" + text + "\" border=0 alt=\"" + StringResourceManager.GetString(LocStringId.RSSButton_Alt_Text) + "\"/></a>");
			string valueToEncode = m_strFeedTitle;
			if (string.IsNullOrEmpty(m_strFeedTitle))
			{
				valueToEncode = sPList.Title;
			}
			output.Write("<link rel=\"alternate\" type=\"application/rss+xml\" title=\"");
			output.Write(SPHttpUtility.HtmlEncode(valueToEncode));
			output.Write("\" href=\"");
			output.Write(SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(urlToEncode, allowHashParameter: true, encodeUnicodeCharacters: true)));
			if (Guid.Empty != empty)
			{
				output.Write("?List=");
				output.Write(SPHttpUtility.UrlKeyValueEncode(empty.ToString()));
			}
			output.WriteLine("\"/>");
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(946433388u, ULSCat.msoulscat_webpart_cs, ULSTraceLevel.Medium, "RssButtonRender: Caught exception." + ex.StackTrace);
		}
		catch (FileNotFoundException ex2)
		{
			ULS.SendTraceTag(946433389u, ULSCat.msoulscat_webpart_cs, ULSTraceLevel.Medium, "RssButtonRender: Caught exception." + ex2.StackTrace);
		}
	}
}

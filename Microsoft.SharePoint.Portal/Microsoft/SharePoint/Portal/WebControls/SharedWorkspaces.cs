using System;
using System.Collections;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Xml.Serialization;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:portal:myworkspaceswebpart")]
public class SharedWorkspaces : WebPartLoc
{
	internal class LastModifiedWebDescending : IComparer
	{
		public int Compare(object x, object y)
		{
			SPWeb sPWeb = (SPWeb)x;
			SPWeb sPWeb2 = (SPWeb)y;
			int num = sPWeb.LastItemModifiedDate.CompareTo(sPWeb2.LastItemModifiedDate);
			return checked(num * -1);
		}
	}

	private bool m_bShowDetails = true;

	private string m_strDetailsLink;

	private LocStringId lsidNone = LocStringId.MyPersonalSpace_MyNoWorkspaces_Text;

	private SPSite m_objSite;

	private SPWeb m_objRootWeb;

	[DefaultValue(true)]
	[Resources("MyPage_SharedWorkspaces_ShowDetails_Text", "", "")]
	[WebPartStorage(Storage.Personal)]
	public bool ShowDetails
	{
		get
		{
			return m_bShowDetails;
		}
		set
		{
			m_bShowDetails = value;
		}
	}

	public SharedWorkspaces()
	{
		Title = StringResourceManager.GetString(LocStringId.MyPage_SharedWorkspaces_Title_Text);
		base.PreRender += PreRenderControl;
	}

	private void PreRenderControl(object sender, EventArgs e)
	{
		if (!(Page is IPersonalPage))
		{
			if (PortalContext.Current == null)
			{
				lsidNone = LocStringId.MyPersonalSpace_NoWorkspaces_Text;
				m_objSite = SPControl.GetContextSite(HttpContext.Current);
				m_objRootWeb = SPControl.GetContextWeb(HttpContext.Current);
				m_strDetailsLink = PersonalSpaceGlobal.EnsureTrailingSlash(m_objSite.ServerRelativeUrl) + "_layouts/" + m_objRootWeb.Language.ToString(CultureInfo.CurrentCulture) + "/mngsubwebs.aspx";
				TitleUrl = m_strDetailsLink;
			}
			else
			{
				lsidNone = LocStringId.MyPersonalSpace_InvalidWorkspacesPart_Text;
			}
			return;
		}
		if (!((IPersonalPage)Page).IsPersonal)
		{
			if (((IPersonalPage)Page).IsProfileError || ((IPersonalPage)Page).PersonalSite == null)
			{
				Hidden = true;
			}
			else
			{
				lsidNone = LocStringId.MyPersonalSpace_NoWorkspaces_Text;
			}
		}
		m_objSite = ((IPersonalPage)Page).PersonalSite;
		m_objRootWeb = ((IPersonalPage)Page).PersonalWeb;
		m_strDetailsLink = ((IPersonalPage)Page).PersonalSiteLayoutsUrl + "mngsubwebs.aspx";
		TitleUrl = m_strDetailsLink;
	}

	private void RenderError(HtmlTextWriter output, LocStringId id)
	{
		string value = (m_bShowDetails ? " colspan=3" : "");
		output.Write("<tr><td width=1></td><td");
		output.Write(value);
		output.Write(" class=\"ms-vb\">");
		output.Write(StringResourceManager.GetString(id));
		output.Write("</td></tr>");
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter output)
	{
		StopProcessingRequestIfNotNeeded();
		if (!Visible)
		{
			return;
		}
		output.WriteLine("<table cellspacing=1 cellpadding=1 width=\"100%\">");
		try
		{
			if (m_objSite == null)
			{
				RenderError(output, lsidNone);
			}
			else
			{
				ArrayList arrayList = new ArrayList();
				ArrayList arrayList2 = new ArrayList();
				ArrayList arrayList3 = new ArrayList();
				foreach (SPWeb item in m_objRootWeb.GetSubwebsForCurrentUser())
				{
					string webTemplate = item.WebTemplate;
					if (webTemplate.Equals("STS", StringComparison.OrdinalIgnoreCase) && item.Configuration == 2)
					{
						arrayList.Add(item);
					}
					else if (webTemplate.StartsWith("MPS", StringComparison.OrdinalIgnoreCase))
					{
						arrayList2.Add(item);
					}
					else if (!item.IsRootWeb)
					{
						arrayList3.Add(item);
					}
				}
				if (arrayList.Count == 0 && arrayList2.Count == 0 && arrayList3.Count == 0)
				{
					RenderError(output, lsidNone);
				}
				else
				{
					if (arrayList.Count > 0)
					{
						RenderSection(output, arrayList, "d", LocStringId.MyPage_SharedWorkspaces_Documents_Text, bShowHeadings: true);
					}
					if (arrayList2.Count > 0)
					{
						RenderSection(output, arrayList2, "m", LocStringId.MyPage_SharedWorkspaces_Meetings_Text, arrayList.Count == 0);
					}
					if (arrayList3.Count > 0)
					{
						RenderSection(output, arrayList3, "s", LocStringId.MyPage_SharedWorkspaces_Subwebs_Text, arrayList.Count == 0 && arrayList2.Count == 0);
					}
					if (arrayList.Count > 5 || arrayList2.Count > 5 || arrayList3.Count > 5)
					{
						RenderShowAll(output);
					}
				}
			}
		}
		catch (Exception)
		{
			RenderError(output, lsidNone);
		}
		output.WriteLine("</table>");
	}

	private void RenderShowAll(HtmlTextWriter output)
	{
		string strDetailsLink = m_strDetailsLink;
		string value = (m_bShowDetails ? " colspan=3" : "");
		output.Write("<tr><td></td><td");
		output.Write(value);
		output.Write(">");
		output.Write("<table cellspacing=0 cellpadding=0><tr><td width=0 class=\"ms-pvtbicon\"><img src=\"/_layouts/images/trans.gif\" alt=\"\" /></td>");
		output.Write("<td class=\"ms-pvtbbutton\">");
		output.Write("<a href=\"");
		SPHttpUtility.HtmlUrlAttributeEncode(strDetailsLink, output);
		output.Write("\">");
		output.Write(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MyPage_SharedWorkspaces_ShowAll_Text)));
		output.Write("</a>");
		output.Write("</td></tr></table>");
		output.Write("</td></tr>");
	}

	private void RenderSection(HtmlTextWriter output, ArrayList objWorkspaces, string strAccessKey, LocStringId header, bool bShowHeadings)
	{
		RenderHeader(output, header, bShowHeadings);
		IComparer comparer = new LastModifiedWebDescending();
		objWorkspaces.Sort(comparer);
		int num = 0;
		foreach (SPWeb objWorkspace in objWorkspaces)
		{
			num = checked(num + 1);
			string valueToEncode = ((objWorkspace.Title.Length > 0) ? objWorkspace.Title : objWorkspace.Name);
			output.Write("<tr><td width=1></td><td>");
			output.Write("<table width=\"100%\" cellspacing=0 cellpadding=0 style=\"table-layout: fixed;\"><tr><td class=\"ms-vb\" style=\"word-wrap: break-word;\"><a href=\"");
			SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(objWorkspace.Url, allowHashParameter: false, encodeUnicodeCharacters: true), output);
			output.Write("\"");
			if (num == 1)
			{
				output.Write(" accesskey=\"");
				output.Write(HttpEncodingUtility.HtmlAttributeEncode(strAccessKey));
				output.Write("\"");
			}
			output.Write(">");
			SPHttpUtility.HtmlEncode(valueToEncode, output);
			output.WriteLine("</a></td></tr></table></td>");
			if (m_bShowDetails)
			{
				string valueToEncode2 = "";
				string valueToEncode3 = "";
				try
				{
					valueToEncode2 = SPUtility.TimeDeltaAsString(objWorkspace.LastItemModifiedDate, DateTime.Now.ToUniversalTime());
					valueToEncode3 = SPUtility.FormatDate(m_objRootWeb, objWorkspace.Created, SPDateFormat.DateTime);
				}
				catch (Exception)
				{
				}
				output.Write("<td class=\"ms-vb\" nowrap>");
				SPHttpUtility.HtmlEncode(valueToEncode2, output);
				output.Write("</td>");
				output.Write("<td class=\"ms-vb\" nowrap>");
				SPHttpUtility.HtmlEncode(valueToEncode3, output);
				output.Write("</td>");
				output.WriteLine("</tr>");
			}
			if (num >= 5)
			{
				break;
			}
		}
	}

	private void RenderHeader(HtmlTextWriter output, LocStringId id, bool bShowHeadings)
	{
		output.Write("<tr><td></td><td class=\"ms-vb ms-announcementtitle\" nowrap>");
		output.Write(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(id)));
		output.Write("</td>");
		if (bShowHeadings && m_bShowDetails)
		{
			output.Write("<td class=\"ms-vb ms-announcementtitle\" nowrap>");
			output.Write("<img src=\"/_layouts/images/trans.gif\" alt=\"\" align=left width=1 height=1 />");
			output.Write(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MyPage_SharedWorkspaces_LastUsed_Text)));
			output.Write("</td>");
			output.Write("<td class=\"ms-vb ms-announcementtitle\" nowrap>");
			output.Write("<img src=\"/_layouts/images/trans.gif\" alt=\"\" align=left width=1 height=1 />");
			output.Write(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MyPage_SharedWorkspaces_CreatedOn_Text)));
			output.Write("</td>");
		}
		output.WriteLine("</tr>");
	}
}

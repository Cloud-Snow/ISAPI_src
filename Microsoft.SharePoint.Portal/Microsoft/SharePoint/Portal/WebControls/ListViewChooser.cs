using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control is obsolete.")]
[ParseChildren(ChildrenAsProperties = false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ListViewChooser : Control, INamingContainer
{
	public bool IsInCMC;

	public bool DefaultToFirst = true;

	private string m_strTitleText;

	private LocStringId m_lsidTitleText;

	private string m_strConsoleViewParam;

	public string DefaultView;

	private bool m_bSupportWss;

	private bool m_IsInHierarchyManager;

	public LocStringId TitleTextLocId
	{
		get
		{
			return m_lsidTitleText;
		}
		set
		{
			m_lsidTitleText = value;
			m_strTitleText = StringResourceManager.GetString(m_lsidTitleText);
		}
	}

	public bool IsInHierarchyManager => m_IsInHierarchyManager;

	public bool SupportWss
	{
		get
		{
			return m_bSupportWss;
		}
		set
		{
			m_bSupportWss = value;
		}
	}

	public string SelectedID
	{
		get
		{
			string text = null;
			if (IsInCMC)
			{
				text = m_strConsoleViewParam;
			}
			else if (HttpContext.Current.Request.HttpMethod == "GET")
			{
				text = m_strConsoleViewParam;
			}
			else if (HttpContext.Current.Request.HttpMethod == "POST")
			{
				text = SPRequestParameterUtility.GetValue<string>(Page.Request, "ConsoleView", SPRequestParameterSource.Form);
				if (text == null)
				{
					text = m_strConsoleViewParam;
				}
			}
			if (text == null && DefaultToFirst)
			{
				ListViewChooserItem listViewChooserItem = null;
				foreach (Control control in Controls)
				{
					if (control is ListViewChooserItem)
					{
						listViewChooserItem = (ListViewChooserItem)control;
						break;
					}
				}
				if (listViewChooserItem != null)
				{
					text = listViewChooserItem.ItemID;
				}
			}
			return text;
		}
	}

	public ListViewChooser()
	{
	}

	/// <param name="output"></param>
	protected override void Render(HtmlTextWriter output)
	{
		output.WriteLine("<table width=\"100%\" border=\"0\" cellspacing=\"0\" cellpadding=\"0\" class=\"");
		output.WriteLine(SupportWss ? "ms-pvtb" : "ms-view");
		output.WriteLine("\" id=\"SPSWC_ListViewChooser\">");
		if (m_strTitleText != null && m_strTitleText.Length > 0)
		{
			output.Write("<tr><td colspan=\"2\" class=\"");
			output.WriteLine(SupportWss ? "ms-pvtbt" : "ms-viewhead");
			output.Write("\">");
			SPHttpUtility.HtmlEncode(StringResourceManager.GetString(m_lsidTitleText), output);
			output.Write("</td></tr>");
		}
		output.WriteLine("<tr height=\"3px\" style=\"padding-top:0px;padding-bottom:0px\"><td><img alt=\"\" src=\"");
		SPHttpUtility.HtmlUrlAttributeEncode(ResourceFilePath.SharedImageUrl("trans.gif"), output);
		output.WriteLine("\"></td></tr>");
		base.Render(output);
		output.WriteLine("</table>");
	}

	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		m_strConsoleViewParam = SPRequestParameterUtility.GetValue<string>(Page.Request, "ConsoleView");
		if (m_strConsoleViewParam == null)
		{
			m_strConsoleViewParam = DefaultView;
		}
		if (m_strConsoleViewParam == null || m_strConsoleViewParam == string.Empty)
		{
			m_IsInHierarchyManager = true;
		}
		else
		{
			if (m_strConsoleViewParam.IndexOf("#") > 0)
			{
				m_strConsoleViewParam = m_strConsoleViewParam.Substring(0, m_strConsoleViewParam.IndexOf("#"));
			}
			m_IsInHierarchyManager = m_strConsoleViewParam.Equals("Hierarchy") || m_strConsoleViewParam.Equals("KeywordViewItem");
		}
		base.OnInit(e);
	}
}

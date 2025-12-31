using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Renders a list by using a specified view. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ListView : WebControl
{
	private SPView m_view;

	private SPList m_list;

	private string m_viewHtml = string.Empty;

	/// <summary>Gets or sets the ID of the list view. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the ID of the list view. </returns>
	public string ViewId
	{
		get
		{
			if (ViewState["ViewId"] is string result)
			{
				return result;
			}
			return string.Empty;
		}
		set
		{
			ViewState["ViewId"] = value;
		}
	}

	/// <summary>Gets or sets the ID of the list that is rendered.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the ID of the list. </returns>
	public string ListId
	{
		get
		{
			if (ViewState["ListId"] is string result)
			{
				return result;
			}
			return string.Empty;
		}
		set
		{
			ViewState["ListId"] = value;
		}
	}

	/// <summary>Gets the list that is rendered.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPList" /> that is identified by the <see cref="P:Microsoft.SharePoint.WebControls.ListView.ListId" /> property. </returns>
	public SPList List
	{
		get
		{
			if (m_list == null)
			{
				SPWeb contextWeb = SPControl.GetContextWeb(Context);
				if (ListId == "UserInfo")
				{
					m_list = contextWeb.SiteUserInfoList;
				}
				else
				{
					m_list = contextWeb.Lists.GetList(new Guid(ListId), fetchMetadata: true);
				}
			}
			return m_list;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!string.IsNullOrEmpty(ViewId))
		{
			try
			{
				Guid guid = new Guid(ViewId);
				m_view = List.Views[guid];
			}
			catch (ArgumentOutOfRangeException)
			{
			}
			catch (FormatException)
			{
			}
		}
		if (m_view == null)
		{
			m_view = List.DefaultView;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (Visible)
		{
			SPWeb contextWeb = SPControl.GetContextWeb(Context);
			if (contextWeb != null && contextWeb.Request != null)
			{
				contextWeb.Request.SetVar(contextWeb.Url, "MasterVersion", contextWeb.UIVersion.ToString(CultureInfo.InvariantCulture));
			}
			m_viewHtml = List.RenderAsHtml(null, m_view);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter writer)
	{
		writer.Write(m_viewHtml);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.ListView" /> class. </summary>
	public ListView()
	{
	}
}

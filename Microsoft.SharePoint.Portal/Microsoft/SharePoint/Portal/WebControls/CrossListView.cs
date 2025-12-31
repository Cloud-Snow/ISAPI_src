using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class CrossListView : PlaceHolder
{
	private string m_Title;

	private bool? m_ShouldRenderTasks;

	private bool m_RenderTasks;

	private SPWeb m_web;

	private string m_AccountName;

	private string m_HideFileTypes;

	private bool m_IsMySiteViewer;

	public string Title
	{
		get
		{
			return m_Title;
		}
		set
		{
			m_Title = value;
		}
	}

	internal bool ShouldRenderTasks
	{
		get
		{
			if (!m_ShouldRenderTasks.HasValue)
			{
				m_ShouldRenderTasks = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ShowTasks") == "1";
			}
			return m_ShouldRenderTasks.Value;
		}
		set
		{
			m_ShouldRenderTasks = value;
		}
	}

	public bool RenderTasks
	{
		get
		{
			return m_RenderTasks;
		}
		set
		{
			m_RenderTasks = value;
		}
	}

	internal SPWeb Web
	{
		get
		{
			if (m_web == null)
			{
				m_web = SPControl.GetContextWeb(Context);
			}
			return m_web;
		}
		set
		{
			m_web = value;
		}
	}

	internal string AccountName
	{
		get
		{
			if (m_AccountName == null)
			{
				m_AccountName = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "AccountName");
				if (!string.IsNullOrEmpty(m_AccountName) && Web.Site.WebApplication.UseClaimsAuthentication && !SPClaimProviderManager.IsEncodedClaim(m_AccountName))
				{
					SPClaim sPClaim = SPActiveDirectoryClaimProvider.CreateUserClaim(m_AccountName);
					if (sPClaim != null)
					{
						m_AccountName = sPClaim.ToEncodedString();
					}
				}
			}
			return m_AccountName;
		}
		set
		{
			m_AccountName = value;
		}
	}

	public string HideFileTypes
	{
		get
		{
			return m_HideFileTypes;
		}
		set
		{
			m_HideFileTypes = value;
		}
	}

	internal bool IsMySiteViewer
	{
		get
		{
			return m_IsMySiteViewer;
		}
		set
		{
			m_IsMySiteViewer = value;
		}
	}

	protected override void OnInit(EventArgs e)
	{
		if (!ShouldRenderTasks && RenderTasks)
		{
			Visible = false;
			return;
		}
		SPUser sPUser = null;
		if (!string.IsNullOrEmpty(AccountName))
		{
			try
			{
				sPUser = Web.SiteUsers[AccountName];
			}
			catch (SPException)
			{
			}
		}
		else
		{
			sPUser = Web.CurrentUser;
		}
		if (sPUser == null)
		{
			Visible = false;
			return;
		}
		AggregationWebPart aggregationWebPart;
		if (RenderTasks)
		{
			aggregationWebPart = new UserTasksWebPart();
		}
		else
		{
			UserDocsWebPart userDocsWebPart = new UserDocsWebPart();
			userDocsWebPart.HideFileTypes = m_HideFileTypes;
			if (IsMySiteViewer)
			{
				userDocsWebPart.QueryLastModifiedBy = true;
				userDocsWebPart.QueryCreatedBy = false;
				userDocsWebPart.QueryCheckedOutBy = false;
			}
			aggregationWebPart = userDocsWebPart;
		}
		aggregationWebPart.FramedPart = true;
		aggregationWebPart.UserId = sPUser.ID.ToString(CultureInfo.InvariantCulture);
		aggregationWebPart.Title = Title;
		aggregationWebPart.Web = Web;
		if (!ShouldRenderTasks)
		{
			aggregationWebPart.ChromeType = PartChromeType.None;
		}
		else
		{
			aggregationWebPart.ChromeType = PartChromeType.TitleOnly;
		}
		Controls.Add(new LiteralControl("<tr><td>"));
		Controls.Add(aggregationWebPart);
		Controls.Add(new LiteralControl("</td></tr><tr><td><div class=\"ms-PartSpacingVertical\"></div></td></tr>"));
	}
}

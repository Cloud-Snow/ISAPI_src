using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchAdministration : WebPartPage
{
	protected Literal pageDescriptiveText;

	protected WebPartZone LinksZone;

	protected SPPageStatusSetter pageStatus;

	public Guid SearchApplicationId
	{
		get
		{
			if (ViewState["SearchApplicationId"] != null)
			{
				return (Guid)ViewState["SearchApplicationId"];
			}
			return Guid.Empty;
		}
		set
		{
			ViewState["SearchApplicationId"] = value;
		}
	}

	protected bool IsReadOnlyMode
	{
		get
		{
			if (ViewState["ReadOnlyMode"] == null)
			{
				return false;
			}
			return (bool)ViewState["ReadOnlyMode"];
		}
		set
		{
			ViewState["ReadOnlyMode"] = value;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SearchServiceApplication searchServiceApplication = null;
		if (HttpContext.Current != null)
		{
			searchServiceApplication = SearchApplicationAdminPageBase.GetCurrentSearchApplication(HttpContext.Current.Request, cached: true);
			if (!(searchServiceApplication != null))
			{
				SearchApplicationNotSelectedException ex = new SearchApplicationNotSelectedException();
				throw new SPException(ex.Message, ex);
			}
			SearchApplicationId = searchServiceApplication.Id;
			IsReadOnlyMode = Microsoft.Office.Server.Search.Query.UserVerification.IsAdminWithReadOnlyAccess(searchServiceApplication);
		}
		pageDescriptiveText.Visible = false;
		Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSearchAdminWithLeastPrivilege(searchServiceApplication);
		LinksZone.Visible = !IsReadOnlyMode;
		ScriptLink.Register(Page, "spgridview.js", localizable: false);
		if (!Page.ClientScript.IsClientScriptBlockRegistered(SearchApplicationAdminPageBase.NtscScriptKey))
		{
			Page.ClientScript.RegisterClientScriptBlock(GetType(), SearchApplicationAdminPageBase.NtscScriptKey, SearchApplicationAdminPageBase.GetNtscJavaScript());
		}
		Control siteMapPathControl = GetSiteMapPathControl(this);
		if (siteMapPathControl != null)
		{
			while (siteMapPathControl.Controls.Count > 1)
			{
				siteMapPathControl.Controls.RemoveAt(1);
			}
		}
	}

	private static ListSiteMapPath GetSiteMapPathControl(Control c)
	{
		if (c is ListSiteMapPath result)
		{
			return result;
		}
		foreach (Control control in c.Controls)
		{
			ListSiteMapPath siteMapPathControl = GetSiteMapPathControl(control);
			if (siteMapPathControl != null)
			{
				return siteMapPathControl;
			}
		}
		return null;
	}
}

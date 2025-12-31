using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the MyRegionalSettingsButton component.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class MyRegionalSettingsButton : FormButton
{
	/// <summary>Gets the button ID.</summary>
	/// <returns>A string that contains the button ID.</returns>
	public override string ButtonID
	{
		get
		{
			if (base.ButtonID == null)
			{
				return "diidIOMyRegionalSettings";
			}
			return base.ButtonID;
		}
	}

	private bool GetMyRegionalSettingsPageUri(out string userSettingsUri)
	{
		if (!SPUtility.TryGetLanguageAndRegionSettingsEditorUrl(base.Web.CurrentUser, base.Web, RedirectUrl, out var editorUri))
		{
			userSettingsUri = string.Empty;
			return false;
		}
		userSettingsUri = editorUri.ToString();
		return true;
	}

	/// <summary>Handles the load event of an MyRegionalSettingsButton object.</summary>
	/// <param name="e">An EventArgs object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		if (base.Web.CurrentUser == null || base.Web.CurrentUser.ID != base.ItemId || !base.Web.DoesUserHavePermissions(SPBasePermissions.EditMyUserInfo))
		{
			Visible = false;
		}
		if (base.Web.IsRootWeb && base.Web.Site.WebApplication.Sites["/"] != null && base.Web.Site.WebApplication.Sites["/"].SiteId == base.Web.Site.SiteId && base.Web.Site.WebApplication is SPAdministrationWebApplication)
		{
			Visible = false;
		}
		base.OnLoad(e);
		if (!Visible)
		{
			return;
		}
		if (string.IsNullOrEmpty(base.Text))
		{
			if (SPUtility.ContextCompatibilityLevel >= 15)
			{
				base.Text = SPHttpUtility.NoEncode(SPResource.GetString("ButtonTextMyRegionalSettings_15"));
			}
			else
			{
				base.Text = SPHttpUtility.NoEncode(SPResource.GetString("ButtonTextMyRegionalSettings"));
			}
		}
		if (string.IsNullOrEmpty(AccessKey))
		{
			AccessKey = SPResource.GetString("ButtonTextMyRegionalSettingsAK");
		}
		if (string.IsNullOrEmpty(base.OnClientClick) && base.List != null)
		{
			if (!GetMyRegionalSettingsPageUri(out var userSettingsUri))
			{
				Visible = false;
			}
			else
			{
				base.NavigateUrl = userSettingsUri;
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls. MyRegionalSettingsButton" /> class. </summary>
	public MyRegionalSettingsButton()
	{
	}
}

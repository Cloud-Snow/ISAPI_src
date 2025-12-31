using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the WikiEditItemButton component.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WikiEditItemButton : EditItemButton
{
	/// <summary>Gets or sets a value that indicates whether the button is visible on the current form. </summary>
	/// <returns>true if the button is visible on the current form; otherwise, false. </returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (base.List == null || base.ListItem == null || base.ItemContext.FormContext.IsFolder)
			{
				return false;
			}
			return base.Visible;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.Visible = value;
		}
	}

	/// <summary>Gets the URL for redirection.</summary>
	/// <returns>A string that contains the redirect URL.</returns>
	public override string RedirectUrl => string.Empty;

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Page is WikiEditPage)
		{
			return;
		}
		SPContext current = SPContext.Current;
		if (current.ContextPageInfo != null && !current.ContextPageInfo.GhostedPage && base.ListItem.ParentList.BaseType == SPBaseType.DocumentLibrary)
		{
			string urlEncodedUrl = null;
			SPListItem listItem = base.ListItem;
			if (listItem.DoesUserHavePermissionsForUI(SPBasePermissions.EditListItems))
			{
				urlEncodedUrl = Utility.MakeLayoutsServerRelative("reghost.aspx");
				urlEncodedUrl = urlEncodedUrl + "?Url=" + SPHttpUtility.UrlKeyValueEncode(listItem.File.ServerRelativeUrl);
				urlEncodedUrl = urlEncodedUrl + "&Source=" + SPHttpUtility.UrlPathEncode(listItem.File.ServerRelativeUrl, allowHashParameter: false);
				urlEncodedUrl = SPHttpUtility.UrlPathEncode(urlEncodedUrl, allowHashParameter: false);
			}
			string script = WikiEditPage.BuildRevertContentStreamStatusScript(urlEncodedUrl);
			SPPageContentManager.RegisterStartupScript(this, typeof(WikiEditItemButton), "customizedPageWarning", script);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.WikiEditItemButton" /> class.</summary>
	public WikiEditItemButton()
	{
	}
}

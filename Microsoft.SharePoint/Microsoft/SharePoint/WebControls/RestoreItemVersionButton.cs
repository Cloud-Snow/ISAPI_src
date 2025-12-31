using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a RestoreItemButton component.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class RestoreItemVersionButton : FormButton
{
	private string m_command = "Ribbon.ListForm.Display.Manage.RestoreItemVersion";

	/// <summary>Gets the button ID.</summary>
	/// <returns>A string that contains the button ID.</returns>
	public override string ButtonID
	{
		get
		{
			if (base.ButtonID == null)
			{
				return "diidIORestoreItemVersion";
			}
			return base.ButtonID;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public override string RibbonCommand => m_command;

	/// <summary>Handles the initialization event of an RestoreItemVersionButton object.</summary>
	/// <param name="e">An EventArgs object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (string.IsNullOrEmpty(base.Text))
		{
			base.Text = SPHttpUtility.NoEncode(SPResource.GetString("RestoreThisVersion"));
		}
		if (string.IsNullOrEmpty(AccessKey))
		{
			AccessKey = SPResource.GetString("RestoreThisVersionAK");
		}
		if (string.IsNullOrEmpty(base.OnClientClick))
		{
			base.OnClientClick = "return RestoreItemVersionConfirmation();";
		}
		base.PermissionContext = PermissionContext.CurrentItem;
		if (base.Permissions == SPBasePermissions.EmptyMask)
		{
			base.Permissions = SPBasePermissions.EditListItems;
		}
	}

	/// <summary>Handles the click event of an RestoreItemVersionButton object.</summary>
	/// <param name="e">An EventArgs object that contains the event data.</param>
	protected override void OnClick(EventArgs e)
	{
		RestoreItemVersion();
	}

	/// <summary>Restores the associated list item to its previous version</summary>
	protected virtual void RestoreItemVersion()
	{
		if (base.ItemContext != null && !base.ItemContext.IsCurrentItemVersion)
		{
			if (base.ItemContext.File != null && (base.ItemContext.ListItem == null || base.ItemContext.File.InDocumentLibrary))
			{
				base.ItemContext.File.Versions.RestoreByID(base.ItemContext.ItemVersion);
			}
			else
			{
				base.ItemContext.ListItem.Versions.RestoreByID(base.ItemContext.ItemVersion);
			}
		}
		string url;
		if (base.List.BaseTemplate == SPListTemplateType.WebPageLibrary)
		{
			url = base.ListItem.File.ServerRelativeUrl;
		}
		else
		{
			string defaultViewUrl = base.List.DefaultViewUrl;
			url = base.Web.Site.MakeFullUrl(base.List.ParentWebUrl) + "/" + SPUtility.ContextLayoutsFolder + "/versions.aspx?list=" + base.ListIdForUrlKeyValue + "&FileName=" + SPHttpUtility.UrlKeyValueEncode((string)base.Item["FileRef"]) + "&Id=" + SPHttpUtility.UrlKeyValueEncode(base.Item.ID.ToString(CultureInfo.InvariantCulture)) + "&Source=" + SPHttpUtility.UrlKeyValueEncode(base.List.ParentWeb.Site.MakeFullUrl(defaultViewUrl));
		}
		Context.Response.Redirect(url);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls. RestoreItemVersionButton" /> component.</summary>
	public RestoreItemVersionButton()
	{
	}
}

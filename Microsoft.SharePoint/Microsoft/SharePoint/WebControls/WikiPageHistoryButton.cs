using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the WikiPageHistoryButton component.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class WikiPageHistoryButton : FormButton
{
	/// <summary>Gets or sets a value that indicates whether the button is visible on the current form. </summary>
	/// <returns>true if the button is visible on the current form; otherwise, false. </returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (base.List == null || !base.List.EnableVersioning || base.ListItem == null || base.ItemContext.FormContext.IsFolder)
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

	/// <summary>Handles the Load event.</summary>
	/// <param name="e">An EventArgs that contains the event data. 
	/// </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Visible)
		{
			if (string.IsNullOrEmpty(base.NavigateUrl))
			{
				base.NavigateUrl = base.Web.GetServerRelativeUrlFromUrl(SPUtility.ContextLayoutsFolder + "/VersionDiff.aspx") + "?List=" + base.ListIdForUrlKeyValue + "&ID=" + SPHttpUtility.UrlKeyValueEncode(Convert.ToString(base.ItemId, CultureInfo.InvariantCulture));
			}
			base.PermissionContext = PermissionContext.CurrentItem;
			if (base.Permissions == SPBasePermissions.EmptyMask)
			{
				base.Permissions = SPBasePermissions.ViewVersions;
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.WikiPageHistoryButton" /> class.</summary>
	public WikiPageHistoryButton()
	{
	}
}

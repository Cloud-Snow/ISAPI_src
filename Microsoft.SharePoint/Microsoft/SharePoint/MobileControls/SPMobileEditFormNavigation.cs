using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a link to a form that enables the editing of a particular item from a list. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileEditFormNavigation : SPMobileLinkNavigation
{
	/// <summary>Gets a value indicating whether the hyperlink is visible.</summary>
	/// <returns>true if the hyperlink is visible; otherwise, false.</returns>
	protected override bool DisplayNavigation
	{
		get
		{
			if (List.HasExternalDataSource && !List.DataSource.SupportsUpdate)
			{
				return false;
			}
			return AllowEdit(ListItem);
		}
	}

	/// <summary>Gets the URL of the content type of the current list item.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the content type of the current list item.</returns>
	protected override string ContentTypeUrl
	{
		get
		{
			if (ListItem == null || ListItem.ContentType == null)
			{
				return base.ContentTypeUrl;
			}
			return ListItem.ContentType.MobileEditFormUrl;
		}
	}

	/// <summary>Gets the URL of the edit form for the list item.</summary>
	/// <returns>A <see cref="T:System.String" /> representing the URL of the form on which the list item can be edited.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override string GenerateUrl()
	{
		string editFormUrl = SPMobileUtility.GetEditFormUrl(View, Item, SharePointContext);
		return SPMobileUtility.TryAppendFilterQueryStringsFromCurrentUrl(editFormUrl);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileEditFormNavigation" /> class. </summary>
	public SPMobileEditFormNavigation()
	{
	}
}

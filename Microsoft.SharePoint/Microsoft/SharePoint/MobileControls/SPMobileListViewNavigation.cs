using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a link to a page that shows a list. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileListViewNavigation : SPMobileLinkNavigation
{
	/// <summary>Gets or sets the text for the link. </summary>
	/// <returns>A <see cref="T:System.String" /> representing the text of the link.</returns>
	public override string Text
	{
		get
		{
			if (!string.IsNullOrEmpty(base.Text))
			{
				return base.Text;
			}
			string text = ((List != null) ? List.Title : string.Empty);
			if (string.IsNullOrEmpty(text))
			{
				return string.Empty;
			}
			if (AppendWebTitleToText && Web != null)
			{
				CultureInfo invariantCulture = CultureInfo.InvariantCulture;
				string format = SPResource.GetString("MobileNavigationTextWithWebTitle");
				string ellipsisString = SPMobileUtility.GetEllipsisString(Web.Title, base.WebTitleLimit);
				return string.Format(invariantCulture, format, new object[2] { text, ellipsisString });
			}
			return text;
		}
		set
		{
			base.Text = value;
		}
	}

	/// <summary>Gets a value indicating whether the hyperlink is visible.</summary>
	/// <returns>true if the hyperlink is visible; otherwise, false.</returns>
	protected override bool DisplayNavigation
	{
		get
		{
			if (List.DoesUserHavePermissionsForUI(SPBasePermissions.ViewListItems))
			{
				return null != View;
			}
			return false;
		}
	}

	/// <summary>Gets the URL of the page that displays the list.</summary>
	/// <returns>A <see cref="T:System.String" /> representing the URL of the page that displays the list.</returns>
	protected override string GenerateUrl()
	{
		string text = SPMobileUtility.GetViewUrl(List, View, SharePointContext, MobileContext.CurrentFolder);
		if (string.IsNullOrEmpty(text))
		{
			return string.Empty;
		}
		string filterFieldQueryString = SPMobileUtility.GetFilterFieldQueryString();
		if (!string.IsNullOrEmpty(filterFieldQueryString))
		{
			string filterValueQueryString = SPMobileUtility.GetFilterValueQueryString();
			text = SPMobileUtility.AppendFilterFieldQueryString(text, filterFieldQueryString);
			text = SPMobileUtility.AppendFilterValueQueryString(text, filterValueQueryString);
		}
		return text;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileListViewNavigation" /> class. </summary>
	public SPMobileListViewNavigation()
	{
	}
}

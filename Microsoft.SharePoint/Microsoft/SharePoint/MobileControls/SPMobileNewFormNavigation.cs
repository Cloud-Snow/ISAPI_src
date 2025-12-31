using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a link to a form on which a user can create a new item for a list. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileNewFormNavigation : SPMobileLinkNavigation
{
	/// <summary>Gets a value indicating whether the hyperlink is visible.</summary>
	/// <returns>true if the hyperlink is visible; otherwise, false.</returns>
	protected override bool DisplayNavigation
	{
		get
		{
			if (List.HasExternalDataSource && !List.DataSource.SupportsCreate)
			{
				return false;
			}
			return AllowNew(List);
		}
	}

	/// <summary>Gets the URL of the content type of the list item to be created.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the content type of the item.</returns>
	protected override string ContentTypeUrl
	{
		get
		{
			SPContentType defaultContentType = SPMobileUtility.GetDefaultContentType(List);
			if (defaultContentType == null)
			{
				return base.ContentTypeUrl;
			}
			return defaultContentType.MobileNewFormUrl;
		}
	}

	/// <summary>Gets the URL of the form for creating new items.</summary>
	/// <returns>A <see cref="T:System.String" /> representing the URL of the new item form.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override string GenerateUrl()
	{
		string newFormUrl = SPMobileUtility.GetNewFormUrl(View, SharePointContext);
		return SPMobileUtility.TryAppendFilterQueryStringsFromCurrentUrl(newFormUrl);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileNewFormNavigation" /> class. </summary>
	public SPMobileNewFormNavigation()
	{
	}
}

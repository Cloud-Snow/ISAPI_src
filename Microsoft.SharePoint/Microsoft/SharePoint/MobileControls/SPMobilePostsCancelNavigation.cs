using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable cancel control on a Create Post form for a mobile blog site.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobilePostsCancelNavigation : SPMobileCancelNavigation
{
	/// <summary>Gets the URL of the display form for the current post, or the URL of the home page of the mobile blog site. This is the page that opens when a user clicks the Cancel control.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the display form for the current post if the URL contains the query string "ID=&lt;item id&gt;"; otherwise, the URL of the home page of the mobile blog site.</returns>
	public override string RedirectUrl
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			string empty = string.Empty;
			string urlKey = "ID";
			int urlKeyValueAsInt = SPMobileUtility.GetUrlKeyValueAsInt(HttpContext.Current, urlKey);
			if (urlKeyValueAsInt == -1)
			{
				string pageFileName = "bloghome.aspx";
				empty = SPMobileUtility.GetPageUrl(pageFileName, Web);
				if (!string.IsNullOrEmpty(empty))
				{
					empty = MoblogUtility.AppendViewType(empty, flipViewType: false);
					empty = MoblogUtility.AppendCategory(empty);
				}
			}
			else
			{
				string pageFileName2 = "disppost.aspx";
				empty = SPMobileUtility.GetUrlWithListId(pageFileName2, List);
				if (!string.IsNullOrEmpty(empty))
				{
					return SPMobileUtility.AppendListItemId(empty, ListItem, SharePointContext);
				}
			}
			return empty;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobilePostsCancelNavigation" /> class. </summary>
	public SPMobilePostsCancelNavigation()
	{
	}
}

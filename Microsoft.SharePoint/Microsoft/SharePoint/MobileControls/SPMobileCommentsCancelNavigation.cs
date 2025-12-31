using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable Cancel control on a create comment form for a mobile blog site.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileCommentsCancelNavigation : SPMobileCancelNavigation
{
	/// <summary>Gets the URL of View Comments page for the current blog post. This is the page that will open when a user clicks the Cancel control.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the View Comments page for the current blog post.</returns>
	public override string RedirectUrl
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			string pageFileName = "viewcomment.aspx";
			string text = SPMobileUtility.GetUrlWithListId(pageFileName, List);
			if (!string.IsNullOrEmpty(text))
			{
				text = MoblogUtility.AppendPostId(text);
				text = SPMobileUtility.AppendViewModeQueryString(text, SPMobilePageViewMode.Detail);
			}
			return text;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileCommentsCancelNavigation" /> class. </summary>
	public SPMobileCommentsCancelNavigation()
	{
	}
}

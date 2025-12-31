using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a link to a form on which a user can create a new post on a mobile blog site. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobilePostsNewFormNavigation : SPMobileNewFormNavigation
{
	/// <summary>Gets the list to which the item is to be added. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list to which the item is added.</returns>
	public override SPList List => MoblogUtility.GetPostsList(MobileContext);

	protected override string PageFileName
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return "newpost.aspx";
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override string GenerateUrl()
	{
		string text = SPMobileUtility.GetUrlWithListId(PageFileName, List);
		if (!string.IsNullOrEmpty(text))
		{
			text = MoblogUtility.AppendViewType(text, flipViewType: false);
			text = MoblogUtility.AppendCategory(text);
		}
		return text;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobilePostsNewFormNavigation" /> class. </summary>
	public SPMobilePostsNewFormNavigation()
	{
	}
}

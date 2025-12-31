using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable control on a "create comment" form, for a mobile blog site, that saves the comment.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileCommentsSaveNavigation : SPMobileSaveNavigation
{
	/// <summary>Gets the URL of the page that opens, following the save operation, when a user clicks the save comment control.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the blog site page that opens when the save operation completes.</returns>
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

	public override bool TrySaveItem()
	{
		int postId = MoblogUtility.GetPostId();
		if (postId != -1 || ListItem != null)
		{
			ListItem["PostTitle"] = postId;
		}
		return base.TrySaveItem();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileCommentsSaveNavigation" /> class. </summary>
	public SPMobileCommentsSaveNavigation()
	{
	}
}

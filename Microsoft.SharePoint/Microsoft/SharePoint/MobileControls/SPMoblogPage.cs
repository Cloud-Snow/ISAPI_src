using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Represents a page on a type of SharePoint site that is designed for viewing on the small screens of mobile devices. </summary>
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public class SPMoblogPage : SPMobilePage
{
	/// <summary>Represents the method that handles the <see cref="E:System.Web.UI.Control.Init" /> event of a <see cref="T:Microsoft.SharePoint.MobileControls.SPMoblogPage" />. </summary>
	/// <param name="e">An <see cref="T:System.EventArgs" /> object that contains the event data. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		SPContext context = SPContext.GetContext(Context);
		if (context != null)
		{
			SPList postsList = MoblogUtility.GetPostsList(context.MobileContext);
			SPList commentsList = MoblogUtility.GetCommentsList(context.MobileContext);
			SPList categoriesList = MoblogUtility.GetCategoriesList(context.MobileContext);
			bool flag = postsList != null && !string.IsNullOrEmpty(postsList.MobileDefaultViewUrl);
			bool flag2 = commentsList != null && !string.IsNullOrEmpty(commentsList.MobileDefaultViewUrl);
			bool flag3 = categoriesList != null && !string.IsNullOrEmpty(categoriesList.MobileDefaultViewUrl);
			if (!flag || !flag2 || !flag3)
			{
				throw new SPException(SPResource.GetString("MoblogAccessBlockedError"));
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMoblogPage" /> class. </summary>
	public SPMoblogPage()
	{
	}
}

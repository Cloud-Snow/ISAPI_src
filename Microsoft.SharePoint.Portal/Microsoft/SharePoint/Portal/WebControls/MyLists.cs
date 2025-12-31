using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control is no longer applicable and has been deprecated.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MyLists : MyListsCommon
{
	public MyLists()
	{
		base.Title = StringResourceManager.GetString(LocStringId.MyPage_MyListsActionBar_Title_Text);
	}

	protected override void PreRenderControl(object sender, EventArgs e)
	{
		SPWeb sPWeb = null;
		IPersonalPage personalPage = Page as IPersonalPage;
		sPWeb = ((personalPage == null) ? SPControl.GetContextWeb(HttpContext.Current) : personalPage.PersonalWeb);
		if (sPWeb != null)
		{
			LoadListsFromWeb(sPWeb);
		}
		else
		{
			bool canCreatePersonalSite = personalPage.MyProfile.CanCreatePersonalSite;
			Visible = canCreatePersonalSite;
		}
		LoadListsForRender();
	}
}

using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control is no longer applicable and has been deprecated.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SharedPages : MyPagesCommon
{
	public SharedPages()
	{
		base.Title = StringResourceManager.GetString(LocStringId.MyPage_SharedPagesActionBar_Title_Text);
	}

	protected override void PreRenderControl(object sender, EventArgs e)
	{
		if (Page is IPersonalPage)
		{
			if (((IPersonalPage)Page).IsProfileError)
			{
				Visible = false;
				return;
			}
			UserProfile profile = ((IPersonalPage)Page).Profile;
			SPWeb personalWeb = ((IPersonalPage)Page).PersonalWeb;
			if (personalWeb != null)
			{
				SPList sPList = personalWeb.Lists[Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("MyPage_MyPagesActionBar_Title_Text")];
				if (sPList != null)
				{
					string detailLink = PersonalSpaceGlobal.EnsureTrailingSlash(profile.MakePersonalSiteUrl()) + sPList.DefaultViewUrl;
					base.DetailLink = detailLink;
				}
			}
			if (((IPersonalPage)Page).PersonalWeb == null)
			{
				Controls.Add(new LiteralControl("<tr><td class=\"ms-vb\">" + SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MyPersonalSpace_NoPages_Text)) + "</td></tr>"));
			}
			else
			{
				LoadPages(((IPersonalPage)Page).PersonalWeb);
			}
		}
		else if (!DesignTimeHtmlProviderHelper.IsRenderingDesignTime)
		{
			Controls.Add(new LiteralControl("<tr><td class=\"ms-vb\">" + SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MyPersonalSpace_NoLists_Text)) + "</td></tr>"));
		}
	}
}

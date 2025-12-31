using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class PersonalSpaceTitleBar : WebControl, IDesignTimeHtmlProvider
{
	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		return StringResourceManager.GetString(LocStringId.AudienceMemb_PrefNameCol_Text);
	}

	protected override void Render(HtmlTextWriter output)
	{
		UserProfile ownerProfile = IdentityControl.GetOwnerProfile(HttpContext.Current.Handler as Page, SPControl.GetContextWeb(HttpContext.Current));
		if (ownerProfile == null)
		{
			SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MyPage_PageTitle_Error_Text), output);
			return;
		}
		bool flag = false;
		bool flag2 = false;
		string text = HttpUtility.UrlDecode(SPAlternateUrl.ContextUri.AbsoluteUri);
		if (text.ToUpperInvariant().Contains("Person.aspx".ToUpperInvariant()))
		{
			flag = true;
		}
		else if (text.ToUpperInvariant().Contains("MyPeople.aspx".ToUpperInvariant()))
		{
			flag2 = true;
		}
		if (flag)
		{
			string strLongString = (string)ownerProfile["PreferredName"].Value;
			strLongString = SearchCommon.TrimAndChopStringBySize(strLongString, 50);
			string localizedString = SPUtility.GetLocalizedString("$Resources:spscore,GlobalQuickLaunch_ProfileNotSelf_Text;", null, checked((uint)CultureInfo.CurrentUICulture.LCID));
			localizedString = string.Format(CultureInfo.CurrentUICulture, localizedString, new object[1] { strLongString });
			SPHttpUtility.HtmlEncode(localizedString, output);
		}
		else if (flag2)
		{
			if (ownerProfile.IsSelf)
			{
				SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MultPages_FollowedPeopleSelf_Label), output);
			}
			else
			{
				SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MultPages_FollowedPeople_Label), output);
			}
		}
	}
}

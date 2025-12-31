using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Portal.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PersonalSpaceMainHeading : WebControl, IDesignTimeHtmlProvider
{
	private bool m_bTitleMode;

	public bool TitleMode
	{
		get
		{
			return m_bTitleMode;
		}
		set
		{
			m_bTitleMode = value;
		}
	}

	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		if (TitleMode)
		{
			return SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.MyPersonalSpace_PageTitle_Text), new object[1] { StringResourceManager.GetString(LocStringId.AudienceMemb_PrefNameCol_Text) }));
		}
		return SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.AudienceMemb_PrefNameCol_Text));
	}

	protected override void Render(HtmlTextWriter output)
	{
		UserProfile pageProfile = ProfilePropertyLoader.GetPageProfile(Page);
		if (pageProfile == null)
		{
			SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MyPage_PageTitle_Error_Text), output);
			return;
		}
		string strLongString = (string)pageProfile["PreferredName"].Value;
		strLongString = SearchCommon.TrimAndChopStringBySize(strLongString, 50);
		if (TitleMode)
		{
			SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.MyPersonalSpace_PageTitle_Text), new object[1] { strLongString }), output);
			return;
		}
		AddHiddenHeading(output, strLongString);
		output.Write("<SPAN>");
		AdminUIGlobal.RenderIMPawn(output, "user_" + ClientID, (string)pageProfile["WorkEmail"].Value, (string)pageProfile["SPS-SipAddress"].Value, fShowOfflinePawn: true);
		output.Write("</SPAN>");
		output.Write(" ");
		string text = (string)pageProfile["SPS-PhoneticDisplayName"].Value;
		if (string.IsNullOrEmpty(text))
		{
			SPHttpUtility.HtmlEncode(strLongString, output);
			return;
		}
		output.Write("<RUBY><RB>");
		SPHttpUtility.HtmlEncode(strLongString, output);
		output.Write("</RB><RP>");
		SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.UserProfile_PhoneticNameOpenSeparater));
		output.Write("</RP><RT>");
		SPHttpUtility.HtmlEncode(text, output);
		output.Write("</RT><RP>");
		SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.UserProfile_PhoneticNameCloseSeparater));
		output.Write("</RP></RUBY>");
	}

	private static void AddHiddenHeading(HtmlTextWriter output, string PreferredName)
	{
		output.Write("<h1 class=\"ms-hidden\">");
		SPHttpUtility.HtmlEncode(PreferredName, output);
		output.Write("</h1>");
	}
}

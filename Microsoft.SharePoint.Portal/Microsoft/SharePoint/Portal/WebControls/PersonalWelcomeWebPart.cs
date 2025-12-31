using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PersonalWelcomeWebPart : WebPartLoc
{
	protected override string DesignTimeHtml
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder(1024);
			StringWriter writer = new StringWriter(stringBuilder, CultureInfo.CurrentCulture);
			HtmlTextWriter writer2 = new HtmlTextWriter(writer);
			Render(writer2);
			return stringBuilder.ToString();
		}
	}

	public PersonalWelcomeWebPart()
	{
		Title = StringResourceManager.GetString(LocStringId.PersonalSiteOnet_WebPart_Welcome);
	}

	private static void RenderLink(HtmlTextWriter writer, LocStringId stringId, string targetUrl, bool useUrlAttributeEncoder)
	{
		string empty = string.Empty;
		empty = ((!useUrlAttributeEncoder) ? HttpEncodingUtility.HtmlAttributeEncode(targetUrl) : SPHttpUtility.HtmlUrlAttributeEncode(targetUrl));
		string text = string.Format(CultureInfo.InvariantCulture, "<a href='{0}'>", new object[1] { empty });
		string text2 = "</a>";
		string value = string.Format(CultureInfo.InvariantCulture, SPHttpUtility.HtmlEncode(StringResourceManager.GetString(stringId)), new object[2] { text, text2 });
		writer.Write("<div style='padding: 3px 0px;'><span class='ms-vb'>");
		writer.Write("  <img style='vertical-align: middle; padding-right: 2px;' src='/_layouts/images/discbul.gif' alt=''/>  ");
		writer.Write("</span><span>");
		writer.Write(value);
		writer.Write("</span></div>");
	}

	protected override void Render(HtmlTextWriter writer)
	{
		UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
		string mySitePortalLayoutsUrl = UserProfileGlobal.GetMySitePortalLayoutsUrl(userProfile, string.Empty);
		writer.Write("<div>");
		RenderLink(writer, LocStringId.PersonalSiteOnet_WebPart_Welcome_Content1, mySitePortalLayoutsUrl + "EditProfile.aspx", useUrlAttributeEncoder: true);
		RenderLink(writer, LocStringId.PersonalSiteOnet_WebPart_Welcome_Content2, mySitePortalLayoutsUrl + "MyContactLinks.aspx", useUrlAttributeEncoder: true);
		RenderLink(writer, LocStringId.PersonalSiteOnet_WebPart_Welcome_Content3, mySitePortalLayoutsUrl + "EditProfile.aspx", useUrlAttributeEncoder: true);
		RenderLink(writer, LocStringId.PersonalSiteOnet_WebPart_Welcome_Content4, "?DisplayMode=Design", useUrlAttributeEncoder: true);
		RenderLink(writer, LocStringId.PersonalSiteOnet_WebPart_Welcome_Content6, "javascript:HelpWindowKey(\"MySite\")", useUrlAttributeEncoder: false);
		writer.Write("</div>");
	}
}

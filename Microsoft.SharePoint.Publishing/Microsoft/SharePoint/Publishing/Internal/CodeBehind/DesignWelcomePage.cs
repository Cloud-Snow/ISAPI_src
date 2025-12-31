using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class DesignWelcomePage : DesignPage
{
	protected EncodedLiteral welcomePageText;

	protected EncodedLiteral welcomePageBullet1;

	protected EncodedLiteral welcomePageBullet2;

	protected EncodedLiteral welcomePageTextEnd;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		base.SubTitle = Resources.GetString("HtmlDesignManagerWelcomePageTitle");
		welcomePageText.Text = string.Format(CultureInfo.InvariantCulture, Resources.GetString("HtmlDesignManagerWelcomePageTextMain"), new object[1] { "http://go.microsoft.com/fwlink/?LinkId=402673" });
		welcomePageBullet1.Text = string.Format(CultureInfo.InvariantCulture, Resources.GetString("HtmlDesignManagerWelcomePageTextBullet1"), new object[1] { SiteAdminUrls.GetUrl(SiteAdminPages.DesignImport) });
		welcomePageBullet2.Text = string.Format(CultureInfo.InvariantCulture, Resources.GetString("HtmlDesignManagerWelcomePageTextBullet2"), new object[1] { SiteAdminUrls.GetUrl(SiteAdminPages.DesignGallery) });
		welcomePageTextEnd.Text = string.Format(CultureInfo.InvariantCulture, Resources.GetString("HtmlDesignManagerWelcomePageTextEnd"), new object[1] { "http://go.microsoft.com/fwlink/?LinkId=402674" });
	}
}

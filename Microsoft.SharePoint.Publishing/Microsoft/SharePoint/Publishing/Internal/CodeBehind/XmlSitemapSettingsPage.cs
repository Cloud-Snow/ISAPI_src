using System;
using System.Security;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class XmlSitemapSettingsPage : BasePublishingPage
{
	private const string ReturnUrl = "settings.aspx";

	protected Label parentUrlLabel;

	protected TextBox seoRobotsTxtTextArea;

	protected Label errorMessage;

	protected override bool RequireSiteAdministrator => true;

	public static string CurrentWebContext => SPContext.GetContext(HttpContext.Current).Web.ServerRelativeUrl;

	protected override void OnLoad(EventArgs e)
	{
		ULS.SendTraceTag(812251u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "XmlSitemapSettingsPage.OnLoad");
		base.OnLoad(e);
		bool flag = false;
		if (!base.Site.IISAllowsAnonymous)
		{
			errorMessage.Text += Resources.GetString("SitemapWebAppMissingAnonymousAccessError");
			flag = true;
		}
		if (!base.Site.RootWeb.AllowAnonymousAccess)
		{
			errorMessage.Text += Resources.GetFormattedString("SitemapRootWebMissingAnonymousAccessError", CommonUtilities.ConcatUrls(SPUtility.GetWebLayoutsFolder(base.Web), "user.aspx"));
			flag = true;
		}
		if (flag)
		{
			errorMessage.Text = Resources.GetString("SitemapWebAppCanNotGenerateSitemap") + errorMessage.Text;
		}
		if (!Page.IsPostBack)
		{
			using (SeoSettings seoSettings = SeoSettingsFactory.CreateSeoSettings(base.Site))
			{
				seoRobotsTxtTextArea.Text = seoSettings.RobotsTxt;
			}
		}
	}

	protected void HandleOkayButton(object sender, EventArgs e)
	{
		ULS.SendTraceTag(812252u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "XmlSitemapSettingsPage.HandleOkayButton");
		try
		{
			if (!SPUtility.ValidateFormDigest() || !Page.IsPostBack)
			{
				throw new SecurityException(Resources.GetString("ErrorSecurityValidationFailed"));
			}
			using (SeoSettings seoSettings = SeoSettingsFactory.CreateSeoSettings(base.Site))
			{
				seoSettings.RobotsTxt = seoRobotsTxtTextArea.Text;
				seoSettings.Update();
			}
			RobotsTxtWriter robotsTxtWriter = new RobotsTxtWriter(base.Site);
			robotsTxtWriter.WriteRobotsTxt();
			ULS.SendTraceTag(812253u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "XmlSitemapSettingsPage.HandleOkayButton; Redirecting to page : {0}", "settings.aspx");
			SPUtility.Redirect("settings.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(812254u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "XmlSitemapSettingsPage.HandleOkayButton; Exception: {0}.", ex.ToString());
			throw;
		}
	}
}

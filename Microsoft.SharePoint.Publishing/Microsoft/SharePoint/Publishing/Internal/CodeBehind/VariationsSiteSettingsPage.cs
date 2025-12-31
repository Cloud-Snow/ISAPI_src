using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class VariationsSiteSettingsPage : BasePublishingPage
{
	protected Literal pageTitleinTitlePage;

	protected Label pageDescription;

	protected override void OnLoad(EventArgs e)
	{
		base.Web.Site.RootWeb.CheckPermissions(SPBasePermissions.ManageWeb);
		base.OnLoad(e);
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(base.Web);
		CancelUrl = base.Request.QueryString["Source"];
		if (publishingWeb.IsInVariationSourceHierarchy)
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(SiteAdminUrls.GetUrl(SiteAdminPages.CreateVariation));
			stringBuilder.Append("?mode=web&");
			stringBuilder.Append("VariationsPageBase");
			stringBuilder.Append("=");
			ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(base.Web);
			stringBuilder.Append(objectSerializer.Id);
			stringBuilder.Append("&Source=");
			stringBuilder.Append(base.Request.QueryString["Source"]);
			SPUtility.Redirect(stringBuilder.ToString(), SPRedirectFlags.Default, HttpContext.Current);
		}
		else if (publishingWeb.IsInVariationHierarchy)
		{
			pageTitleinTitlePage.Text = Resources.GetString("VariationsErrorSiteInVariationsTargetHierarchyTitle");
			pageDescription.Text = Resources.GetString("VariationsErrorSiteInVariationsTargetHierarchyDescription");
		}
		else
		{
			CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(base.Site, SPContext.Current.Site.Zone, forceRefresh: false);
			if (cachedVariationSettings.SpawnedLabels != null && cachedVariationSettings.SpawnedLabels.Count > 0)
			{
				pageTitleinTitlePage.Text = Resources.GetString("VariationsErrorSiteOutsideVariationsHierarchyTitle");
				VariationLabel sourceLabel = cachedVariationSettings.SourceLabel;
				pageDescription.Text = string.Format(CultureInfo.InvariantCulture, Resources.GetString("VariationsErrorSiteOutsideVariationsHierarchyDescription"), new object[1] { sourceLabel.TopWebUrl });
			}
			else
			{
				pageTitleinTitlePage.Text = Resources.GetString("VariationsErrorSiteNotInVariationsHierarchyTitle");
				pageDescription.Text = string.Format(CultureInfo.InvariantCulture, Resources.GetString("VariationsErrorSiteNotInVariationsHierarchyDescription"), new object[1] { CommonUtilities.ConvertToAbsoluteUrl(SPUtility.GetLayoutsFolder(base.Site) + "/VariationLabels.aspx", base.Site) });
			}
		}
	}

	protected void HandleOkayButton(object sender, EventArgs e)
	{
		RedirectToCancelUrl();
	}
}

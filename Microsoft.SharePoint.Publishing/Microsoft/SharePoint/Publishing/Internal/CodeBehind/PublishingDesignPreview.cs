using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class PublishingDesignPreview : UserControl, IFormDelegateControlSource
{
	public void OnFormInit(object objOfInterest)
	{
	}

	public void OnFormSave(object objOfInterest)
	{
		DesignPreviewSaveData designPreviewData = objOfInterest as DesignPreviewSaveData;
		if (designPreviewData == null || designPreviewData.Web.Site.Features[FeatureIds.PublishingResources] == null)
		{
			return;
		}
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "PageSecurityValidationFailed"));
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(designPreviewData.Web.Site.ID);
			using SPWeb web = sPSite.OpenWeb(designPreviewData.Web.ID);
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
			if (designPreviewData.ShouldSetMasterUrl)
			{
				publishingWeb.MasterUrl.SetValue(designPreviewData.LayoutUrl);
			}
			publishingWeb.CustomMasterUrl.SetValue(designPreviewData.LayoutUrl);
			string value = publishingWeb.ThemedCssFolderUrl.Value;
			publishingWeb.ThemedCssFolderUrl.SetValue(designPreviewData.ThemedCssFolderUrl);
			SPTheme.OnPostApplyTheme(publishingWeb.Web, designPreviewData.ThemedCssFolderUrl, value);
		});
		designPreviewData.PropertiesAppliedToWeb = true;
	}
}

using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.OM.FeatureReceivers;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class OfficeServerPublishingWebFeatureHandler : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties receiverProperties)
	{
		CommonUtilities.ConfirmNotNull(receiverProperties, "receiverProperties");
		CommonUtilities.ConfirmNotNull(receiverProperties.Feature, "receiverProperties.Feature");
		CommonUtilities.ConfirmNotNull(receiverProperties.Feature.Parent, "receiverProperties.Feature.Parent");
		ULS.SendTraceTag(4268040u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "OfficeServerPublishingWebFeatureHandler feature activation event handled.");
		try
		{
			SPWeb currentWeb = (SPWeb)receiverProperties.Feature.Parent;
			if (!currentWeb.IsRootWeb)
			{
				return;
			}
			ULS.SendTraceTag(4268041u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "OfficeServerPublishingWebFeatureHandler feature activated for root site.");
			CmsSecurityUtilities.RunWithWebCulture(currentWeb, delegate
			{
				if (currentWeb.Site.CompatibilityLevel >= 15)
				{
					ULS.SendTraceTag(4268042u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Fixing up FileNotFound page URL. CompatibilityLevel:'{0}'", currentWeb.Site.CompatibilityLevel);
					Fixup404ErrorUrl(currentWeb);
				}
				ULS.SendTraceTag(4268043u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "OfficeServerPublishingWebFeatureHandler Feature activation completed successfully.");
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4268044u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "OfficeServerPublishingWebFeatureHandler feature activation failed. Exception: {0}.", ex.ToString());
			throw;
		}
	}

	internal static void Fixup404ErrorUrl(SPWeb currentWeb)
	{
		ULS.SendTraceTag(4268045u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "OfficeServerPublishingWebFeatureHandler, start activating 404 errors for site: {0}", currentWeb.Url);
		if (!currentWeb.IsRootWeb)
		{
			ULS.SendTraceTag(4268046u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "OfficeServerPublishingWebFeatureHandler, Current web is not root web, will not fix up 404 FileNotFoundPage.");
			return;
		}
		string fileNotFoundUrl = currentWeb.Site.FileNotFoundUrl;
		if (string.IsNullOrWhiteSpace(fileNotFoundUrl))
		{
			ULS.SendTraceTag(4268047u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "OfficeServerPublishingWebFeatureHandler, RootWeb FileNotFoundUrl property is null or whitespace.");
			return;
		}
		string serverRelativeUrl = currentWeb.ServerRelativeUrl;
		if (!fileNotFoundUrl.StartsWith(serverRelativeUrl, StringComparison.OrdinalIgnoreCase))
		{
			string text = CommonUtilities.ConcatUrls(serverRelativeUrl, fileNotFoundUrl);
			ULS.SendTraceTag(4268048u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "OfficeServerPublishingWebFeatureHandler, FileNotFoundUrl property does not match server relative Url. Correcting FileNotFoundUrl '{0}'", text);
			currentWeb.Site.FileNotFoundUrl = text;
		}
	}
}

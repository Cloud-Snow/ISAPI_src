using System;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Search.Administration;

internal sealed class SPSearchFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1684825395u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "Installed SPSearchFeatureReceiver feature.");
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1684825396u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "Uninstalled SPSearchFeatureReceiver feature.");
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (properties.Feature == null)
		{
			throw new ArgumentNullException("properties.Feature");
		}
		SPWebApplication sPWebApplication = properties.Feature.Parent as SPWebApplication;
		if (sPWebApplication == null)
		{
			ULS.SendTraceTag(1684825397u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "The parent web application of the SPSearchFeatureReceiver feature is null.");
			throw new ArgumentNullException("properties.Feature.Parent");
		}
		ULS.SendTraceTag(1684825398u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "Activating SPSearchFeatureReceiver feature for web appplication '{0}'.", sPWebApplication.GetResponseUri(SPUrlZone.Default));
		SPSearchService service = SPSearchService.GetService(sPWebApplication.Farm);
		if (service != null)
		{
			string text = service.CrawlAccount;
			if (!string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(1684825399u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "SPSearchFeatureReceiver: Found WSS Search content access account '{0}'.", text);
			}
			else
			{
				text = service.ProcessIdentity.Username;
				ULS.SendTraceTag(1684825400u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "SPSearchFeatureReceiver: Found WSS Search service account '{0}'.", text);
			}
			SearchAdminUtils.EnsureFullReadAccess(sPWebApplication, text);
		}
		ULS.SendTraceTag(1684825401u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "Activated SPSearchFeatureReceiver feature.");
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1684825648u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "Deactivating SPSearchFeatureReceiver feature.");
	}
}

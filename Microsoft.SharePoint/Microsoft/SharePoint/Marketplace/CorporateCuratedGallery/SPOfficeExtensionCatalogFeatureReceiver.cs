using System.Collections.Generic;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Marketplace.CorporateCuratedGallery;

internal sealed class SPOfficeExtensionCatalogFeatureReceiver : SPFeatureReceiver
{
	private SPLog log;

	private SPLog Log
	{
		get
		{
			if (log == null)
			{
				log = SPLog.GetInstance(GetType());
			}
			return log;
		}
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		SPWeb web = properties.Feature.Parent as SPWeb;
		SPCorporateCuratedGalleryHelper.EnsureListOnQuickLaunch(web, "61E874CD-3AC3-4531-8628-28C3ACB78279");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		SPWeb sPWeb = properties.Feature.Parent as SPWeb;
		SPList listByTemplateFeatureId = SPCorporateCuratedGalleryHelper.GetListByTemplateFeatureId(sPWeb, "61E874CD-3AC3-4531-8628-28C3ACB78279");
		if (listByTemplateFeatureId == null)
		{
			Log.ErrorTag(2467106u, "Cannot find app catalog on site {0}.", sPWeb.Url);
			return;
		}
		SPOfficeExtensionCatalogUpgrader sPOfficeExtensionCatalogUpgrader = new SPOfficeExtensionCatalogUpgrader(listByTemplateFeatureId, Log);
		Log.InfoTag(2467107u, "Begin {0} [SPWeb Url={1}]", upgradeActionName, sPWeb.Url);
		switch (upgradeActionName)
		{
		case "EnsureFieldsAndViewsInOfficeExtensionCatalog":
			sPOfficeExtensionCatalogUpgrader.EnsureFieldsAndViews();
			break;
		case "UpdateOECatalogInstanceIcon":
			listByTemplateFeatureId.ImageUrl = SPUrlUtility.CombineUrl(Microsoft.SharePoint.Utilities.SPUtility.GetImagesRoot(sPWeb.Site), "itappcatalog.png");
			listByTemplateFeatureId.Update();
			break;
		case "EnsureIsValidFieldInViewsOfOfficeExtensionCatalog":
			sPOfficeExtensionCatalogUpgrader.EnsureIsValidFieldInViews();
			break;
		case "AddListToQuickLaunch":
			listByTemplateFeatureId.OnQuickLaunch = true;
			listByTemplateFeatureId.Update();
			break;
		}
		Log.InfoTag(2467136u, "End {0}", upgradeActionName);
	}
}

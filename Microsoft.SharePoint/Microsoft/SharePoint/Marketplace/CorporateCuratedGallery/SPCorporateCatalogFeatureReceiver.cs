using System.Collections.Generic;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Marketplace.CorporateCuratedGallery;

internal sealed class SPCorporateCatalogFeatureReceiver : SPFeatureReceiver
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
		SPCorporateCuratedGalleryHelper.EnsureListOnQuickLaunch(web, "0AC11793-9C2F-4CAC-8F22-33F93FAC18F2");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		SPWeb sPWeb = properties.Feature.Parent as SPWeb;
		SPList listByTemplateFeatureId = SPCorporateCuratedGalleryHelper.GetListByTemplateFeatureId(sPWeb, "0AC11793-9C2F-4CAC-8F22-33F93FAC18F2");
		if (listByTemplateFeatureId == null)
		{
			Log.ErrorTag(2467103u, "Cannot find app catalog on site {0}.", sPWeb.Url);
			return;
		}
		SPCorporateCatalogUpgrader sPCorporateCatalogUpgrader = new SPCorporateCatalogUpgrader(listByTemplateFeatureId, Log);
		Log.InfoTag(2467104u, "Begin {0} [SPWeb Url={1}]", upgradeActionName, sPWeb.Url);
		switch (upgradeActionName)
		{
		case "EnsureFieldsAndViews":
			sPCorporateCatalogUpgrader.EnsureFieldsAndViews();
			break;
		case "EnsureDocIconAndLinkFilenameInViews":
			sPCorporateCatalogUpgrader.EnsureDocIconAndLinkFilenameInViews();
			break;
		case "UpdateAppSubtype":
			sPCorporateCatalogUpgrader.UpdateAppSubtype();
			break;
		case "UpdateCorporateCatalogInstanceIcon":
			listByTemplateFeatureId.ImageUrl = SPUrlUtility.CombineUrl(Microsoft.SharePoint.Utilities.SPUtility.GetImagesRoot(sPWeb.Site), "itappcatalog.png");
			listByTemplateFeatureId.Update();
			break;
		case "EnsureViewScope":
			sPCorporateCatalogUpgrader.UpdateViewScope();
			break;
		case "EnsureIsValidAppPackageFieldInViews":
			sPCorporateCatalogUpgrader.EnsureIsValidAppPackageFieldInViews();
			break;
		case "AddListToQuickLaunch":
			listByTemplateFeatureId.OnQuickLaunch = true;
			listByTemplateFeatureId.Update();
			break;
		}
		Log.InfoTag(2467105u, "End {0}", upgradeActionName);
	}
}

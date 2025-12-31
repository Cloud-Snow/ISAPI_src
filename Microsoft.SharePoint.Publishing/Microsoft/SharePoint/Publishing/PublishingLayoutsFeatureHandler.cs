using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Publishing;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class PublishingLayoutsFeatureHandler : SPFeatureReceiver
{
	private const string UpgradeActionRemovePageLayoutGroupEventReceivers = "RemovePageLayoutGroupEventReceivers";

	private const string UpgradeActionRemoveRollupPages = "RemoveRollupPages";

	public override void FeatureActivated(SPFeatureReceiverProperties receiverProperties)
	{
		ULS.SendTraceTag(104010u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "PublishingLayouts Feature activation event handled.");
		SPSite sPSite = receiverProperties.Feature.Parent as SPSite;
		SetInstalledLanguages(sPSite.RootWeb);
	}

	internal static void SetInstalledLanguages(SPWeb rootWeb)
	{
		ULS.SendTraceTag(4798241u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "PublishingLayouts Feature, setting installed languages.");
		LanguageLayoutsHandler languageLayoutsHandler = new LanguageLayoutsHandler(rootWeb);
		languageLayoutsHandler.AddLanguages(languageLayoutsHandler.GetNewLanguages());
		rootWeb.Update();
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties receiverProperties)
	{
		ULS.SendTraceTag(104014u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Publishing Layouts Feature deactivation event handled.");
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties receiverProperties)
	{
		ULS.SendTraceTag(104015u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Publishing Layouts Feature installing.");
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties receiverProperties)
	{
		ULS.SendTraceTag(104016u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Publishing Layouts Feature uninstalling.");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		CommonUtilities.ConfirmNotNull(upgradeActionName, "upgradeActionName");
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		CommonUtilities.ConfirmNotNull(properties.Feature.Parent, "properties.Feature.Parent");
		ULS.SendTraceTag(104017u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "PublishingLayouts Feature upgrade event handled.");
		SPSite sPSite = properties.Feature.Parent as SPSite;
		SPLog instance = SPLog.GetInstance(typeof(PublishingLayoutsFeatureHandler));
		switch (upgradeActionName)
		{
		case "RemovePageLayoutGroupEventReceivers":
		{
			ULS.SendTraceTag(804740u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "PublishingLayouts Feature UpgradeActionRemovePageLayoutGroupEventReceivers started for '{0}'.", sPSite.Url);
			instance.Info("Begin: Remove PageLayoutGroup (and DocSet) event receivers from site '{0}'.", sPSite.Url);
			SPList catalog = sPSite.RootWeb.GetCatalog(SPListTemplateType.MasterPageCatalog);
			PageLayoutGroupEventReceiver.Unregister(catalog);
			instance.Info("End: Remove PageLayoutGroup (and DocSet) event receivers from site '{0}'.", sPSite.Url);
			instance.Info("Start: Remove PageLayoutGroup event receivers from site '{0}'.", sPSite.Url);
			try
			{
				SPContentType sPContentType = null;
				foreach (SPContentType contentType in catalog.ContentTypes)
				{
					if (contentType.Id.IsChildOf(ContentTypeId.PageLayoutGroup))
					{
						sPContentType = contentType;
						break;
					}
				}
				if (sPContentType != null)
				{
					sPContentType.Delete();
				}
				else
				{
					ULS.SendTraceTag(804741u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Page Layout Group content type could not be found in the master page gallery of '{0}'.", sPSite.Url);
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(804742u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Page Layout Group could not be deleted from the master page gallery of '{0}': {1}.", sPSite.Url, ex2.ToString());
			}
			instance.Info("End: Remove PageLayoutGroup event receivers from site '{0}'.", sPSite.Url);
			ULS.SendTraceTag(804743u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "PublishingLayouts Feature UpgradeActionRemovePageLayoutGroupEventReceivers successfully finished for '{0}'.", sPSite.Url);
			break;
		}
		case "RemoveRollupPages":
			ULS.SendTraceTag(2373387u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "PublishingLayouts Feature UpgradeActionRemoveRollupPages started for '{0}'.", sPSite.Url);
			try
			{
				RollupPagesFeatureHandler.RemoveObsoleteRollupPageContent(sPSite, instance);
				ULS.SendTraceTag(2373388u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "RollupPageLayouts Feature UpgradeActionRemoveRollupPages finished for '{0}'.", sPSite.Url);
				break;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2373389u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "PublishingLayouts Feature UpgradeActionRemoveRollupPages failed for '{0}': {1}", sPSite.Url, ex.ToString());
				break;
			}
		}
	}
}

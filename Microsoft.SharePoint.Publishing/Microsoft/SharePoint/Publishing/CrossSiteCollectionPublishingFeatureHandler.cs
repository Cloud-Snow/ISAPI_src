using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Publishing;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class CrossSiteCollectionPublishingFeatureHandler : SPFeatureReceiver
{
	private const string AddReportingFeatureUpgradeAction = "AddReportingFeature";

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("XSPFeatureActivate", TaggingUtilities.ReserveTag(6162459u), TaggingUtilities.ReserveTag(6162460u), TaggingUtilities.ReserveTag(6162461u));
		try
		{
			SPLog.GetInstance(typeof(CrossSiteCollectionPublishingFeatureHandler));
			if (properties.Feature.Parent is SPSite { SiteSubscription: var siteSubscription } sPSite)
			{
				if (siteSubscription == null)
				{
					SPSite.InvalidateCacheEntry(new Uri(sPSite.Url), sPSite.ID);
					using SPSite sPSite2 = new SPSite(sPSite.Url);
					siteSubscription = sPSite2.SiteSubscription;
				}
				if (siteSubscription == null || SPTenantAdmin.CheckTenantLicenses(siteSubscription, "SPO_Enterprise") || !SPFarm.IsSPO)
				{
					ULS.SendTraceTag(4223941u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Proceeding with CrossSiteCollectionPublishing feature activation. subscription is null: " + (siteSubscription == null));
					try
					{
						base.FeatureActivated(properties);
					}
					catch (Exception ex)
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6162462u), ex);
						throw;
					}
					sPReliabilityMonitor.Success();
				}
				else
				{
					sPReliabilityMonitor.ExpectedFailure(4223942u, "Not activating XSP because the site isn't licensed.");
					sPSite.Features.Remove(properties.Definition.Id);
				}
				return;
			}
			sPReliabilityMonitor.ExpectedFailure(4223943u, "Not activating XSP because the site object is null.");
			throw new Exception("Failed to find SPSite object");
		}
		catch (Exception ex2)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex2);
			throw;
		}
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		CommonUtilities.ConfirmNotNull(upgradeActionName, "upgradeActionName");
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		CommonUtilities.ConfirmNotNull(properties.Feature.Parent, "properties.Feature.Parent");
		SPSite sPSite = properties.Feature.Parent as SPSite;
		SPLog instance = SPLog.GetInstance(typeof(CrossSiteCollectionPublishingFeatureHandler));
		string text;
		if (sPSite == null)
		{
			instance.Error("Reporting feature could not be activated because no site was provided");
		}
		else if ((text = upgradeActionName) != null && text == "AddReportingFeature")
		{
			AddReportingFeature(instance, sPSite);
		}
	}

	private static void AddReportingFeature(SPLog log, SPSite site)
	{
		log.Info("Begin: Add Reporting Feature on Site at '{0}'.", site.Url);
		if (site != null && site.WebApplication != null && site.WebApplication.Farm != null && site.WebApplication.Farm.FeatureDefinitions[DlcFeatureIds.Reporting] != null)
		{
			try
			{
				CommonUtilities.ActivateFeature(site.Features, DlcFeatureIds.Reporting, "dlc");
				log.Info("Reporting Feature activated on Site at '{0}'.", site.Url);
			}
			catch (Exception ex)
			{
				log.Error("Reporting feature could not be activated on Site at '{0}' because '{1}'.", site.Url, ex.Message);
			}
		}
		else
		{
			log.Error("CrossSiteCollectionPublishing could not activate Reporting on Site at '{0}'. FeatureDefinition not on the farm.", site.Url);
		}
		log.Info("End: Add Reporting Feature on Site at '{0}'.", site.Url);
	}
}

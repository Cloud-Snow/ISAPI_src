using System;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.SharePoint.Publishing;

[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
internal class CPVAreaEventReceiver : SPWebEventReceiver
{
	internal const string VariationWebDeleteVariationTopWeb = "VariationWebDeleteVariationTopWeb";

	public override void WebMoving(SPWebEventProperties eventProperties)
	{
		Guid siteID = eventProperties.SiteId;
		CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(eventProperties.Web.Site.ID, eventProperties.Web.Site.Zone);
		if (cachedVariationSettings.Labels.Count <= 0)
		{
			return;
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite site = new SPSite(siteID);
			using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(site);
			VariationsPublishingOperationValidator variationsPublishingOperationValidator = new VariationsPublishingOperationValidator(variationSettings, eventProperties.FullUrl, Guid.Empty);
			variationsPublishingOperationValidator.Examine();
			if (variationsPublishingOperationValidator.IsOnVariationTopWeb)
			{
				eventProperties.ErrorMessage = Resources.GetString("VariationWebMoveVariationTopWeb");
				eventProperties.Status = SPEventReceiverStatus.CancelWithError;
			}
		});
	}

	public override void WebMoved(SPWebEventProperties eventProperties)
	{
		if (!PublishingWeb.IsPublishingWeb(eventProperties.Web))
		{
			return;
		}
		CachedVariationSettings cvs = CachedVariationSettings.CreateVariationSettings(eventProperties.Web.Site.ID, eventProperties.Web.Site.Zone);
		if (cvs.Labels.Count <= 0)
		{
			return;
		}
		Guid siteID = eventProperties.SiteId;
		Guid webId = eventProperties.WebId;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(siteID);
			using SPWeb sPWeb = sPSite.OpenWeb(webId);
			using SPWeb sPWeb2 = sPWeb.ParentWeb;
			using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(sPSite);
			VariationsPublishingOperationValidator variationsPublishingOperationValidator = new VariationsPublishingOperationValidator(variationSettings, eventProperties.FullUrl, sPWeb2.ID);
			variationsPublishingOperationValidator.Examine();
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(sPWeb);
			if (variationsPublishingOperationValidator.IsOutOfSomeVariationHierarchy)
			{
				VariationsCleanup.HandleWebMovedOut(publishingWeb, variationSettings.GlobalRelationshipList, variationsPublishingOperationValidator.IsOutOfSourceHierarchy);
				eventProperties.InvalidateWeb();
			}
			if (variationsPublishingOperationValidator.IsIntoVariationSourcePublishingWeb)
			{
				VariationsCleanup.HandleWebMovedIntoSource(publishingWeb);
				eventProperties.InvalidateWeb();
				if (variationSettings.EnableAutoSpawn && PublishingWeb.IsPublishingWeb(sPWeb2))
				{
					PublishingWeb publishingWeb2 = PublishingWeb.GetPublishingWeb(sPWeb2);
					if (publishingWeb2.IsMarkedAsInVariationSourceHierarchy)
					{
						VariationWorkItemHelper.EnqueueCreateTargetWebWorkItem(sPSite, sPWeb, VariationJobType.CreateNewSite, string.Empty, isCreateHierarchies: false, null, cvs);
					}
				}
			}
		});
	}

	public override void WebDeleting(SPWebEventProperties eventProperties)
	{
		if (!PublishingWeb.IsPublishingWeb(eventProperties.Web))
		{
			return;
		}
		WebNavigationSettings webNavigationSettings = new WebNavigationSettings(eventProperties.Web);
		if (!webNavigationSettings.GlobalNavigation.InheritPortalSettingsFromParent)
		{
			HashSet<Tuple<Guid, Guid>> termSetReferences = webNavigationSettings.GetTermSetReferences();
			if (termSetReferences.Count > 0)
			{
				TaxonomySession taxonomySession = TaxonomyNavigation.CreateTaxonomySessionForEdit(eventProperties.Web);
				Dictionary<Guid, TermStore> dictionary = new Dictionary<Guid, TermStore>();
				foreach (Tuple<Guid, Guid> item in termSetReferences)
				{
					TaxonomyNavigation.RemoveAttachedWeb(eventProperties.Web, item.Item1, item.Item2, taxonomySession, dictionary);
				}
				foreach (TermStore value in dictionary.Values)
				{
					try
					{
						value.CommitAll();
					}
					catch (Exception ex)
					{
						ULS.SendExceptionTag(2212503u, ULSCat.msoulscat_CMS_ContentPropagation, ex, "Failed to detach termset from deleted web");
					}
				}
			}
		}
		if (SPImportContext.Current.IsRunning)
		{
			return;
		}
		Guid siteID = eventProperties.SiteId;
		Guid webID = eventProperties.WebId;
		CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(eventProperties.Web.Site.ID, eventProperties.Web.Site.Zone);
		if (cachedVariationSettings.Labels.Count <= 0)
		{
			return;
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(siteID);
			using SPWeb sPWeb = sPSite.OpenWeb(webID);
			using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(sPSite);
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(sPWeb);
			if (variationSettings.RootPublishingWeb != null)
			{
				if (string.Compare(sPWeb.ServerRelativeUrl, variationSettings.RootPublishingWeb.Web.ServerRelativeUrl, ignoreCase: true, CultureInfo.InvariantCulture) == 0)
				{
					if (variationSettings.SpawnedLabels.Count > 0)
					{
						eventProperties.ErrorMessage = Resources.GetString("VariationWebDeleteVariationRootWeb");
						eventProperties.Status = SPEventReceiverStatus.CancelWithError;
					}
					else
					{
						SetVariationRootEntryBlank(variationSettings.GlobalRelationshipList);
					}
					return;
				}
				if (IsSomeVariationHierarchyTopArea(variationSettings, eventProperties.FullUrl))
				{
					eventProperties.ErrorMessage = Resources.GetString("VariationWebDeleteVariationTopWeb");
					eventProperties.Status = SPEventReceiverStatus.CancelWithError;
					return;
				}
			}
			VariationsCleanup.HandleWebDeleting(variationSettings.GlobalRelationshipList, publishingWeb);
			eventProperties.InvalidateWeb();
		});
	}

	private static bool IsSomeVariationHierarchyTopArea(VariationSettings variationSettings, string fullUrl)
	{
		string siteRelativeUrlFromFullUrl = CommonUtilities.GetSiteRelativeUrlFromFullUrl(fullUrl);
		siteRelativeUrlFromFullUrl = CommonUtilities.EnsureUrlStartsAndEndsWithSlash(siteRelativeUrlFromFullUrl);
		foreach (VariationLabel spawnedLabel in variationSettings.SpawnedLabels)
		{
			string siteRelativeUrlFromFullUrl2 = CommonUtilities.GetSiteRelativeUrlFromFullUrl(spawnedLabel.TopWebUrl);
			siteRelativeUrlFromFullUrl2 = CommonUtilities.EnsureUrlStartsAndEndsWithSlash(siteRelativeUrlFromFullUrl2);
			if (string.Compare(siteRelativeUrlFromFullUrl2, siteRelativeUrlFromFullUrl, StringComparison.OrdinalIgnoreCase) == 0)
			{
				return true;
			}
		}
		return false;
	}

	private static void SetVariationRootEntryBlank(SPList relationshipList)
	{
		RelationshipListUtility.SetRelationshipListEntryOfVariationRootWeb(relationshipList, string.Empty);
	}
}

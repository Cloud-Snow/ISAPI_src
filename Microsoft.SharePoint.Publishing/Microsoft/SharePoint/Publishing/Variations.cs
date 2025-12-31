using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.SharePoint.Publishing;

/// <summary>The Variations class exposes essential information about the Variations system in a Site Collection that is activated with the Microsoft Office SharePoint Server 2007 Publishing feature.</summary>
[ClientCallableType(ServerTypeId = "1339cd8a-5dc8-4932-9bb3-32a5bc2c0d48", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Variations
{
	private ReadOnlyCollection<VariationLabel> userAccessibleLabels;

	/// <summary>Static property on the class that returns an object instance of Variations.</summary>
	public static Variations Current => new Variations();

	/// <summary>Returns a collection of objects whose hierarchy has been created and is accessible to the current user.</summary>
	public ReadOnlyCollection<VariationLabel> UserAccessibleLabels
	{
		get
		{
			if (userAccessibleLabels == null)
			{
				InitializeUserAccessibleLabels();
			}
			return userAccessibleLabels;
		}
	}

	private Variations()
	{
	}

	[ClientCallableMethod(RequiredRight = ResourceRight.None, ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	internal static ReadOnlyCollection<VariationLabel> GetLabels()
	{
		if (SPContext.Current == null || SPContext.Current.Site == null)
		{
			throw new InvalidOperationException("Variations.GetLabels() needs a valid context site");
		}
		return GetLabels(SPContext.Current.Site);
	}

	public static ReadOnlyCollection<VariationLabel> GetLabels(SPSite site)
	{
		CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(site.ID);
		return cachedVariationSettings.SpawnedLabels;
	}

	internal static string GetPeerFriendlyUrl(SPWeb web, HttpUrlBuilder currentUrl, VariationLabel requestedLabel, NavigationTerm term)
	{
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		if (publishingWeb.Label == null || publishingWeb.Label.Equals(requestedLabel))
		{
			currentUrl.TryChangeRelativityTo(HttpUrlRelativity.ServerRelative, web);
			return currentUrl.ToString();
		}
		if (term == null)
		{
			return null;
		}
		PublishingWeb publishingWeb2 = null;
		try
		{
			publishingWeb2 = publishingWeb.GetVariation(requestedLabel);
			if (publishingWeb2 == null)
			{
				return null;
			}
			Guid id = term.Id;
			Dictionary<string, NavigationTermSet> cachedNavigationTermSets = publishingWeb2.GetCachedNavigationTermSets(includeInheritedSettings: true, updateTaxonomyCache: false, includePersistedData: true);
			if (cachedNavigationTermSets == null || cachedNavigationTermSets.Count == 0)
			{
				return null;
			}
			NavigationTerm navigationTerm = null;
			NavigationTermSetLookup navigationTermSetLookup = null;
			foreach (NavigationTermSet value in cachedNavigationTermSets.Values)
			{
				navigationTermSetLookup = new NavigationTermSetLookup(value);
				if ((navigationTerm = navigationTermSetLookup.FindTermForId(id)) != null)
				{
					break;
				}
			}
			if (navigationTerm == null)
			{
				return null;
			}
			return FriendlyUrlUtilities.GetServerRelativeFriendlyUrl(navigationTerm);
		}
		finally
		{
			publishingWeb2?.Close();
		}
	}

	[ClientCallableMethod(RequiredRight = ResourceRight.None, ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	internal static string GetPeerUrl(string currentUrl, string labelTitle)
	{
		using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.UseRemoteAPIs))
		{
			using (TaxonomyNavigation.BeginElevationRemovingCsomRestrictions())
			{
				if (SPContext.Current == null || SPContext.Current.Web == null)
				{
					throw new InvalidOperationException("Variations.GetPeerUrl(string sourceUrl, string labelTitle) needs a valid context site");
				}
				return GetPeerUrl(SPContext.Current.Web, currentUrl, labelTitle);
			}
		}
	}

	public static string GetPeerUrl(SPWeb web, string currentUrl, string labelTitle)
	{
		CommonUtilities.ConfirmNotNull(web, "web");
		if (!PublishingWeb.IsPublishingWeb(web))
		{
			throw new ArgumentOutOfRangeException("web");
		}
		ReadOnlyCollection<VariationLabel> labels = GetLabels(web.Site);
		VariationLabel variationLabel = null;
		foreach (VariationLabel item in labels)
		{
			if (string.Compare(item.Title, labelTitle, StringComparison.OrdinalIgnoreCase) == 0)
			{
				variationLabel = item;
				break;
			}
		}
		if (variationLabel == null)
		{
			throw new ArgumentOutOfRangeException("labelTitle");
		}
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		PublishingPage publishingPage = publishingWeb.GetPublishingPage(currentUrl);
		string text = string.Empty;
		HttpUrlBuilder httpUrlBuilder = new HttpUrlBuilder(new Uri(CommonUtilities.ConvertToAbsoluteUrl(currentUrl, web.Site)));
		string[] catalogUrlSegments = null;
		NavigationTerm friendlyUrlTerm = null;
		if (publishingPage != null)
		{
			text = publishingPage.GetVariationUrl(variationLabel);
			if (!string.IsNullOrEmpty(text))
			{
				text = CommonUtilities.GetServerRelativeUrlFromFullUrl(text);
			}
		}
		else
		{
			if (!TaxonomyNavigation.TryParseFriendlyUrl(web.Site, httpUrlBuilder, out friendlyUrlTerm, out catalogUrlSegments))
			{
				throw new ArgumentOutOfRangeException("currentUrl");
			}
			if (friendlyUrlTerm != null && catalogUrlSegments.Length == 0)
			{
				text = GetPeerFriendlyUrl(web, httpUrlBuilder, variationLabel, friendlyUrlTerm);
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			PublishingWeb variation = publishingWeb.GetVariation(variationLabel);
			if (variation != null)
			{
				text = variation.Web.ServerRelativeUrl;
				variation.Close();
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			text = CommonUtilities.GetServerRelativeUrlFromFullUrl(variationLabel.TopWebUrl);
		}
		return text;
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	internal static void UpdateListItems(Guid listId, int[] itemIds)
	{
		if (SPContext.Current == null || SPContext.Current.Web == null || itemIds == null)
		{
			throw new InvalidOperationException("Variations.UpdateListItems() needs a valid context web and list item ids");
		}
		SPList sPList = SPContext.Current.Web.Lists[listId];
		List<Guid> list = new List<Guid>();
		foreach (int id in itemIds)
		{
			SPListItem itemById = sPList.GetItemById(id);
			if (!itemById.DoesUserHavePermissions(SPBasePermissions.EditListItems))
			{
				ULS.SendTraceTag(1860610u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.High, "Attemps to update an item from a user that doesn't have edit permissions on the item: {0}: {1}", itemById.Title, itemById.Url);
				throw new UnauthorizedAccessException();
			}
			list.Add(itemById.UniqueId);
			ULS.SendTraceTag(1406738u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Updating list item {0}: {1}", itemById.Title, itemById.Url);
		}
		PropagateListItemWorkItem.CreateAndEnqueueWorkItem(SPContext.Current.Site.ID, SPContext.Current.Web.ID, listId, list);
	}

	internal static void ReconcileChanges(string targetUrl)
	{
		CommonUtilities.ConfirmNotNullOrEmptyString(targetUrl, "targetUrl");
		using SPSite sPSite = new SPSite(targetUrl);
		using SPWeb sPWeb = sPSite.OpenWeb();
		SPListItem listItem = sPWeb.GetListItem(targetUrl);
		PublishingPage publishingPage = PublishingPage.TryGetPublishingPage(listItem);
		if (publishingPage != null)
		{
			bool flag = publishingPage.ListItem.File.CheckOutType != SPFile.SPCheckOutType.None;
			if (!flag)
			{
				publishingPage.CheckOut();
			}
			publishingPage.ReconciledSourcePageVersion = publishingPage.CurrentSourcePageVersion;
			publishingPage.Update();
			if (!flag)
			{
				publishingPage.CheckIn(string.Empty);
			}
		}
	}

	private void InitializeUserAccessibleLabels()
	{
		ReadOnlyCollection<VariationLabel> spawnedLabels = null;
		string siteUrl = SPContext.Current.Site.Url;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite site = new SPSite(siteUrl);
			using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(site);
			spawnedLabels = variationSettings.SpawnedLabels;
		});
		Collection<VariationLabel> collection = new Collection<VariationLabel>();
		foreach (VariationLabel item in spawnedLabels)
		{
			if (VariationSettings.CanUserAccessWeb(item.TopWebUrl))
			{
				collection.Add(item);
			}
		}
		userAccessibleLabels = new ReadOnlyCollection<VariationLabel>(collection);
	}

	internal static bool AddLabelLocaleToTermStoreLanguages(PublishingWeb pubWeb, TermStore termStore)
	{
		VariationLabel label = pubWeb.Label;
		if (!pubWeb.IsInVariationHierarchy || label == null)
		{
			return false;
		}
		if (!int.TryParse(label.Locale, out var result) || termStore.Languages.Contains(result))
		{
			return false;
		}
		bool flag = false;
		foreach (SPLocale locale in pubWeb.Web.RegionalSettings.Locales)
		{
			if (locale.LCID == result)
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			return false;
		}
		if (!pubWeb.Web.DoesUserHavePermissions(CommonUtilities.DesignerRequiredRightsMask))
		{
			return false;
		}
		ULS.SendTraceTag(2175842u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Variations.AddLabelLocaleToTermStoreLanguages: Adding language {0} to term store {1}.", result, termStore.Name);
		bool shouldRevert = false;
		try
		{
			termStore.RunWithElevation(ref shouldRevert);
			termStore.AddLanguage(result);
		}
		finally
		{
			if (shouldRevert)
			{
				termStore.RevertElevation();
			}
		}
		return true;
	}
}

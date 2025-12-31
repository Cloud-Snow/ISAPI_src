using System;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Text.RegularExpressions;
using BihConsumerInterop;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Publishing.Internal;

internal sealed class VariationSettings : IDisposable
{
	internal const string EnableAutoSpawnPropertyName = "EnableAutoSpawnPropertyName";

	internal const string StopAutoSpawnAfterDeletePropertyName = "AutoSpawnStopAfterDeletePropertyName";

	internal const string CopyResourcesPropertyName = "CopyResourcesPropertyName";

	internal const string SourceVarRootWebTemplatePropertyName = "SourceVarRootWebTemplatePropertyName";

	internal const string SendNotificationEmailPropertyName = "SendNotificationEmailPropertyName";

	internal const string UpdateWebPartsPropertyName = "UpdateWebPartsPropertyName";

	private const string DeploymentInProgress = "DeploymentInProgress";

	internal static BihConsumerRetail bihConsumer = new BihConsumerRetail("", "VariationsBIH");

	private SPSite site;

	private bool siteNeedsToBeDisposed;

	private PublishingWeb rootArea;

	private string rootPublishingWebUrl;

	private ReadOnlyCollection<VariationLabel> labels;

	private ReadOnlyCollection<VariationLabel> spawnedLabels;

	private ReadOnlyCollection<VariationLabel> unspawnedLabels;

	private int lastUnspawnedLabelId;

	private VariationLabel sourceLabel;

	private SPList globalRelationshipList;

	private string filter;

	private SPFolder propertiesStorageFolder;

	private SPList variationLabelsList;

	internal PublishingWeb RootPublishingWeb
	{
		get
		{
			if (rootArea == null)
			{
				rootArea = GetVariationRootPublishingWebFromRelationshipList();
			}
			return rootArea;
		}
		set
		{
			rootArea = value;
			SetVariationRootPublishingWebToRelationshipList(rootArea);
		}
	}

	internal string RootPublishingWebUrl
	{
		get
		{
			if (string.IsNullOrEmpty(rootPublishingWebUrl))
			{
				rootPublishingWebUrl = GetVariationRootPublishingWebUrlFromRelationshipList();
			}
			return rootPublishingWebUrl;
		}
	}

	internal ReadOnlyCollection<VariationLabel> Labels
	{
		get
		{
			if (labels == null)
			{
				InitializeLabels();
			}
			return labels;
		}
	}

	internal SPSite Site => site;

	internal ReadOnlyCollection<VariationLabel> SpawnedLabels
	{
		get
		{
			if (spawnedLabels == null)
			{
				InitializeLabels();
			}
			return spawnedLabels;
		}
	}

	internal ReadOnlyCollection<VariationLabel> UnspawnedLabels
	{
		get
		{
			if (unspawnedLabels == null)
			{
				InitializeLabels();
			}
			return unspawnedLabels;
		}
	}

	internal int LastUnspawnedLabelId
	{
		get
		{
			if (unspawnedLabels == null)
			{
				InitializeLabels();
			}
			return lastUnspawnedLabelId;
		}
	}

	internal VariationLabel SourceLabel
	{
		get
		{
			if (sourceLabel == null)
			{
				InitializeLabels();
			}
			return sourceLabel;
		}
	}

	internal bool UserConfiguredEnableAutoSpawn
	{
		get
		{
			if (PropertiesStorageFolder.Properties["EnableAutoSpawnPropertyName"] != null)
			{
				return Convert.ToBoolean((string)PropertiesStorageFolder.Properties["EnableAutoSpawnPropertyName"], CultureInfo.InvariantCulture);
			}
			return true;
		}
		set
		{
			PropertiesStorageFolder.Properties["EnableAutoSpawnPropertyName"] = value.ToString();
		}
	}

	internal bool EnableAutoSpawn
	{
		get
		{
			if (!UserConfiguredEnableAutoSpawn)
			{
				return false;
			}
			SPFolder deploymentPropertiesStorageFolder = DeploymentPropertiesStorageFolder;
			if (deploymentPropertiesStorageFolder != null)
			{
				string key = "DeploymentInProgress_" + site.ID.ToString();
				return deploymentPropertiesStorageFolder.Properties[key] == null;
			}
			return true;
		}
	}

	internal bool StopAutoSpawnAfterDelete
	{
		get
		{
			if (PropertiesStorageFolder.Properties["AutoSpawnStopAfterDeletePropertyName"] != null)
			{
				return Convert.ToBoolean((string)PropertiesStorageFolder.Properties["AutoSpawnStopAfterDeletePropertyName"], CultureInfo.InvariantCulture);
			}
			return false;
		}
		set
		{
			PropertiesStorageFolder.Properties["AutoSpawnStopAfterDeletePropertyName"] = value.ToString();
		}
	}

	internal bool SendNotificationEmail
	{
		get
		{
			if (PropertiesStorageFolder.Properties["SendNotificationEmailPropertyName"] != null)
			{
				return Convert.ToBoolean((string)PropertiesStorageFolder.Properties["SendNotificationEmailPropertyName"], CultureInfo.InvariantCulture);
			}
			return true;
		}
		set
		{
			PropertiesStorageFolder.Properties["SendNotificationEmailPropertyName"] = value.ToString();
		}
	}

	internal bool CopyResources
	{
		get
		{
			if (PropertiesStorageFolder.Properties["CopyResourcesPropertyName"] != null)
			{
				return Convert.ToBoolean((string)PropertiesStorageFolder.Properties["CopyResourcesPropertyName"], CultureInfo.InvariantCulture);
			}
			return false;
		}
		set
		{
			PropertiesStorageFolder.Properties["CopyResourcesPropertyName"] = value.ToString();
		}
	}

	internal bool UpdateWebParts
	{
		get
		{
			if (PropertiesStorageFolder.Properties["UpdateWebPartsPropertyName"] != null)
			{
				return Convert.ToBoolean((string)PropertiesStorageFolder.Properties["UpdateWebPartsPropertyName"], CultureInfo.InvariantCulture);
			}
			return true;
		}
		set
		{
			PropertiesStorageFolder.Properties["UpdateWebPartsPropertyName"] = value.ToString();
		}
	}

	internal SPList GlobalRelationshipList
	{
		get
		{
			if (globalRelationshipList == null)
			{
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(Site.RootWeb);
				globalRelationshipList = CommonUtilities.GetListByInternalID(Site.RootWeb, publishingWeb.VariationRelationshipsListId);
			}
			return globalRelationshipList;
		}
	}

	internal string SourceRootWebTemplate
	{
		get
		{
			if (PropertiesStorageFolder.Properties["SourceVarRootWebTemplatePropertyName"] != null)
			{
				return (string)PropertiesStorageFolder.Properties["SourceVarRootWebTemplatePropertyName"];
			}
			return RootPublishingWeb.Web.WebTemplate;
		}
		set
		{
			PropertiesStorageFolder.Properties["SourceVarRootWebTemplatePropertyName"] = value.ToString();
		}
	}

	internal string Filter
	{
		get
		{
			return filter;
		}
		set
		{
			filter = value;
		}
	}

	private SPFolder PropertiesStorageFolder
	{
		get
		{
			if (propertiesStorageFolder == null)
			{
				propertiesStorageFolder = GlobalRelationshipList.RootFolder;
			}
			return propertiesStorageFolder;
		}
	}

	private SPFolder DeploymentPropertiesStorageFolder
	{
		get
		{
			if (site.RootWeb != null)
			{
				return site.RootWeb.RootFolder;
			}
			return null;
		}
	}

	internal SPList VariationLabelsList
	{
		get
		{
			if (variationLabelsList == null)
			{
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(Site.RootWeb);
				variationLabelsList = CommonUtilities.GetListByInternalID(Site.RootWeb, publishingWeb.VariationLabelsListId);
			}
			return variationLabelsList;
		}
	}

	internal VariationSettings(SPSite site, bool siteNeedsToBeDisposed)
	{
		this.site = site;
		this.siteNeedsToBeDisposed = siteNeedsToBeDisposed;
	}

	internal void DisableAutoSpawnDuringDeployment(bool disable)
	{
		SPFolder deploymentPropertiesStorageFolder = DeploymentPropertiesStorageFolder;
		if (deploymentPropertiesStorageFolder != null)
		{
			string key = "DeploymentInProgress_" + site.ID.ToString();
			deploymentPropertiesStorageFolder.Properties[key] = (disable ? "true" : null);
			deploymentPropertiesStorageFolder.Update();
		}
	}

	public void Dispose()
	{
		if (site != null && siteNeedsToBeDisposed)
		{
			site.Close();
			site = null;
		}
	}

	public void Close()
	{
		Dispose();
	}

	public void Close(bool closeSite)
	{
		if (site != null && closeSite)
		{
			site.Close();
			site = null;
		}
		Close();
	}

	internal void Update()
	{
		PropertiesStorageFolder.Update();
	}

	private string GetVariationRootPublishingWebUrlFromRelationshipList()
	{
		SPListItem item = null;
		SPWeb parentWeb = GlobalRelationshipList.ParentWeb;
		CmsSecurityUtilities.RunWithAllowUnsafeUpdates(parentWeb, delegate
		{
			item = RelationshipListUtility.GetRelationshipListEntryOfVariationRootWeb(GlobalRelationshipList);
		});
		if (item != null)
		{
			return RelationshipListUtility.GetObjectUrlProperty(item);
		}
		return string.Empty;
	}

	private PublishingWeb GetVariationRootPublishingWebFromRelationshipList()
	{
		PublishingWeb result = null;
		if (!string.IsNullOrEmpty(RootPublishingWebUrl))
		{
			result = PublishingWeb.GetPublishingWeb(new Uri(RootPublishingWebUrl), Site);
		}
		return result;
	}

	private void SetVariationRootPublishingWebToRelationshipList(PublishingWeb area)
	{
		string rootAreaUrl = ((area == null) ? string.Empty : area.Web.ServerRelativeUrl);
		SPWeb parentWeb = GlobalRelationshipList.ParentWeb;
		CmsSecurityUtilities.RunWithAllowUnsafeUpdates(parentWeb, delegate
		{
			RelationshipListUtility.SetRelationshipListEntryOfVariationRootWeb(GlobalRelationshipList, rootAreaUrl);
		});
	}

	private void InitializeLabels()
	{
		SPList sPList = VariationLabelsList;
		Collection<VariationLabel> collection = new Collection<VariationLabel>();
		Collection<VariationLabel> collection2 = new Collection<VariationLabel>();
		Collection<VariationLabel> collection3 = new Collection<VariationLabel>();
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = "<OrderBy><FieldRef Name=\"Title\" Ascending=\"TRUE\"></FieldRef></OrderBy>";
		SPListItemCollection items = sPList.GetItems(sPQuery);
		int num = 0;
		foreach (SPListItem item in items)
		{
			VariationLabel variationLabel = VariationLabel.GetVariationLabel(item);
			ULS.SendTraceTag(1431429u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "InitializeLabels: Found label '{0}'", variationLabel.DisplayName);
			collection.Add(variationLabel);
			if (!variationLabel.IsHierarchyCreated && !variationLabel.IsPendingDeletion)
			{
				ULS.SendTraceTag(1431430u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "InitializeLabels: Found unspawned label '{0}'", variationLabel.DisplayName);
				collection3.Add(variationLabel);
				if (num < item.ID)
				{
					num = item.ID;
				}
			}
			else if (FilterInclude(variationLabel.Title) && !variationLabel.IsPendingDeletion)
			{
				collection2.Add(variationLabel);
			}
			if (variationLabel.IsSource)
			{
				ULS.SendTraceTag(1431431u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "InitializeLabels: Found source label '{0}'", variationLabel.DisplayName);
				if (sourceLabel != null)
				{
					sourceLabel = null;
					return;
				}
				sourceLabel = variationLabel;
			}
		}
		labels = new ReadOnlyCollection<VariationLabel>(collection);
		spawnedLabels = new ReadOnlyCollection<VariationLabel>(collection2);
		unspawnedLabels = new ReadOnlyCollection<VariationLabel>(collection3);
		lastUnspawnedLabelId = num;
	}

	private bool FilterInclude(string target)
	{
		if (string.IsNullOrEmpty(Filter))
		{
			return true;
		}
		Regex regex = new Regex(Filter, RegexOptions.Compiled);
		Match match = regex.Match(target);
		return match.Success;
	}

	internal static bool CanUserAccessWeb(string url)
	{
		bool flag = false;
		bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
		try
		{
			SPSecurity.CatchAccessDeniedException = false;
			using SPSite sPSite = new SPSite(url);
			using SPWeb sPWeb = sPSite.OpenWeb();
			flag = sPWeb.DoesUserHavePermissions(SPBasePermissions.Open);
			sPWeb.Close();
			sPSite.Close();
		}
		finally
		{
			SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
		}
		if (!flag)
		{
			ULS.SendTraceTag(1431432u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CanUserAccessWeb: Current User does not have permission to open web '{0}'.", url);
		}
		return flag;
	}

	internal static bool CanUserAccessPage(string url, SPSite site)
	{
		using (SPWeb contextWeb = site.OpenWeb())
		{
			Uri uri = new Uri(site.Url);
			Uri uri2 = new Uri(url);
			Uri uri3 = uri.MakeRelativeUri(uri2);
			ICacheManager manager = CacheManagerFactory.GetManager(site);
			ICachedPage cachedPage = manager.ObjectFactory.TryGetObject<ICachedPage>(CommonUtilities.EnsureUrlStartsWithSlash(uri3.ToString()), contextWeb);
			if (cachedPage != null)
			{
				return cachedPage.UserHasRights(contextWeb, SPBasePermissions.ViewListItems);
			}
		}
		bool flag = false;
		PublishingPage publishingPage = null;
		bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
		SPWeb webToClose = null;
		try
		{
			SPSecurity.CatchAccessDeniedException = false;
			try
			{
				publishingPage = PublishingPage.GetPublishingPage(url, site, out webToClose);
			}
			catch (UnauthorizedAccessException)
			{
				return false;
			}
			if (publishingPage == null)
			{
				return false;
			}
			flag = publishingPage.ListItem.DoesUserHavePermissions(SPBasePermissions.Open);
		}
		finally
		{
			webToClose?.Close();
			SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
		}
		if (!flag)
		{
			ULS.SendTraceTag(1431433u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CanUserAccessPage: Current User does not have permission to open page '{0}'.", url);
		}
		return flag;
	}
}

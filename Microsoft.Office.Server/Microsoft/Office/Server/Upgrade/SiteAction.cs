using System;
using System.Globalization;
using System.IO;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

internal abstract class SiteAction : SPAction
{
	protected SPSite Site => base.UpgradableObject as SPSite;

	public override void Commit()
	{
	}

	public override void Rollback()
	{
	}

	protected virtual bool ShouldUpgrade()
	{
		return true;
	}

	protected virtual bool ShouldUpgradeWebs()
	{
		return false;
	}

	protected virtual bool ShouldUpgradeWeb(SPWeb web)
	{
		return false;
	}

	protected virtual bool ShouldUpgradeCentralAdmin()
	{
		return false;
	}

	protected void UninstallFeatures(Guid[] featureGuids)
	{
		SPFarm local = SPFarm.Local;
		foreach (Guid guid in featureGuids)
		{
			base.Log.InfoTag(2467604u, string.Format(CultureInfo.InvariantCulture, "Uninstalling Feature Definition {0}", new object[1] { guid }));
			SPFeatureDefinition sPFeatureDefinition = local.FeatureDefinitions[guid];
			if (sPFeatureDefinition != null)
			{
				local.FeatureDefinitions.Remove(guid, force: true);
				base.Log.InfoTag(2467605u, string.Format(CultureInfo.InvariantCulture, "Uninstalled Feature Definition {0}", new object[1] { guid }));
			}
			else
			{
				base.Log.InfoTag(2467606u, string.Format(CultureInfo.InvariantCulture, "Uninstall not needed for Feature Definition {0} (since it is not installed)", new object[1] { guid }));
			}
		}
	}

	protected void InstallFeatures(Guid[] featureGuids, string[] featurePaths)
	{
		SPFarm local = SPFarm.Local;
		for (int i = 0; i < featureGuids.Length; i = checked(i + 1))
		{
			Guid guid = featureGuids[i];
			string text = featurePaths[i];
			base.Log.InfoTag(2467607u, string.Format(CultureInfo.InvariantCulture, "Installing Feature Definition {0} from {1}", new object[2] { guid, text }));
			SPFeatureDefinition sPFeatureDefinition = local.FeatureDefinitions[guid];
			if (sPFeatureDefinition == null)
			{
				local.FeatureDefinitions.Add(text, guid);
				base.Log.InfoTag(2467608u, string.Format(CultureInfo.InvariantCulture, "Installed Feature Definition {0}", new object[1] { guid }));
			}
			else
			{
				base.Log.InfoTag(2467609u, string.Format(CultureInfo.InvariantCulture, "Install not needed for Feature Definition {0} (since it is already installed from {1})", new object[2] { guid, sPFeatureDefinition.RootDirectory }));
			}
		}
	}

	protected void DeactivateFeatures(SPFeatureCollection features, Guid[] featureGuids)
	{
		foreach (Guid featureGuid in featureGuids)
		{
			DeactivateFeature(features, featureGuid, force: false);
		}
	}

	protected void DeactivateFeature(SPFeatureCollection features, Guid featureGuid, bool force)
	{
		SPFeature sPFeature = features[featureGuid];
		if (sPFeature != null && !force)
		{
			base.Log.InfoTag(2467610u, string.Format(CultureInfo.InvariantCulture, "Deactivate feature {0} on global portal {1}", new object[2] { featureGuid, Site.ServerRelativeUrl }));
			features.Remove(featureGuid, force: true);
			return;
		}
		if (force)
		{
			base.Log.InfoTag(2467611u, string.Format(CultureInfo.InvariantCulture, "Force deactivate feature {0} on global portal {1}", new object[2] { featureGuid, Site.ServerRelativeUrl }));
			try
			{
				features.Remove(featureGuid, force: true);
				return;
			}
			catch (InvalidOperationException)
			{
				return;
			}
		}
		base.Log.InfoTag(2467612u, string.Format(CultureInfo.InvariantCulture, "Skipping Deactive web-feature {0} on global portal {1} since it isn't active", new object[2] { featureGuid, Site.ServerRelativeUrl }));
	}

	protected void ActivateFeatures(SPFeatureCollection features, Guid[] featureGuids)
	{
		ActivateFeatures(features, featureGuids, Site.Url);
	}

	protected void ActivateFeatures(SPFeatureCollection features, Guid[] featureGuids, string featureScope)
	{
		foreach (Guid featureGuid in featureGuids)
		{
			ActivateFeature(features, featureGuid, featureScope, force: false);
		}
	}

	protected void ActivateFeature(SPFeatureCollection features, Guid featureGuid, bool force)
	{
		ActivateFeature(features, featureGuid, Site.Url, force);
	}

	protected void ActivateFeature(SPFeatureCollection features, Guid featureGuid, string featureScope, bool force)
	{
		SPFeature sPFeature = features[featureGuid];
		if (sPFeature == null && !force)
		{
			base.Log.InfoTag(2467613u, string.Format(CultureInfo.InvariantCulture, "Activate feature {0} on {1}", new object[2] { featureGuid, featureScope }));
			sPFeature = features.Add(featureGuid);
			if (sPFeature == null)
			{
				base.Log.ErrorTag(2467614u, string.Format(CultureInfo.InvariantCulture, "Feature activation failed for {0}.  Null was returned.", new object[1] { featureGuid }));
			}
		}
		else if (force)
		{
			base.Log.InfoTag(2467615u, string.Format(CultureInfo.InvariantCulture, "Force activate feature {0} on {1}", new object[2] { featureGuid, featureScope }));
			sPFeature = features.Add(featureGuid, force);
			if (sPFeature == null)
			{
				base.Log.ErrorTag(2467616u, string.Format(CultureInfo.InvariantCulture, "Force feature activation failed for {0}.  Null was returned.", new object[1] { featureGuid }));
			}
		}
		else
		{
			base.Log.InfoTag(2467617u, string.Format(CultureInfo.InvariantCulture, "Skipping activate of feature {0} on {1} since it is already active", new object[2] { featureGuid, featureScope }));
		}
	}

	protected void IndexWebFields(SPWeb web, Guid[] fieldIds)
	{
		base.Log.InfoTag(2467618u, "Indexing web fields on web: " + web.Url);
		for (int i = 0; i < fieldIds.Length; i = checked(i + 1))
		{
			SPField sPField = web.Fields[fieldIds[i]];
			base.Log.InfoTag(2467619u, "Adding index to web.Fields[\"{0}\"], title: '{1}'", fieldIds[i], sPField.Title);
			AddNVPIndexForField(sPField, pushChangesToLists: true);
		}
		base.Log.InfoTag(2467648u, "Finished indexing web fields on web: " + web.Url);
	}

	protected void AddNVPIndexesForListFields(SPWeb web, string[] listUrls, string[] fieldNames)
	{
		base.Log.InfoTag(2467649u, "Adding NVP indexes for fields on lists in web: {0}", web.Url);
		for (int i = 0; i < listUrls.Length; i = checked(i + 1))
		{
			base.Log.InfoTag(2467650u, "Adding index to field: '{0}' for list: '{1}'", fieldNames[i], listUrls[i]);
			SPList list = null;
			if (TryGetListByUrl(web, listUrls[i], out list))
			{
				AddNVPIndexForField(list, fieldNames[i]);
				continue;
			}
			base.Log.WarningTag(2467651u, "List '{0}' not found on web '{1}'", listUrls[i], web.ServerRelativeUrl);
		}
		base.Log.InfoTag(2467652u, "Finished adding NVP indexes for fields on lists in web: {0}", web.Url);
	}

	private void AddNVPIndexForField(SPList list, string fieldName)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (string.IsNullOrEmpty(fieldName))
		{
			throw new ArgumentNullException("fieldName");
		}
		try
		{
			SPField field = list.Fields.GetField(fieldName);
			AddNVPIndexForField(field);
		}
		catch (ArgumentException)
		{
			base.Log.WarningTag(2467653u, "Could not find field '{0}' on 1ist '{1}' not found on web '{2}'", fieldName, list.Title, list.ParentWeb.ServerRelativeUrl);
		}
	}

	private void AddNVPIndexForField(SPField field)
	{
		if (field == null)
		{
			throw new ArgumentNullException("field");
		}
		AddNVPIndexForField(field, pushChangesToLists: false);
	}

	private void AddNVPIndexForField(SPField field, bool pushChangesToLists)
	{
		if (field == null)
		{
			throw new ArgumentNullException("field");
		}
		base.Log.InfoTag(2467654u, string.Format(CultureInfo.InvariantCulture, "Setting field '{0}' to be indexed{1}", new object[2]
		{
			field.Title,
			pushChangesToLists ? " and pushing changes down to lists." : ""
		}));
		field.Indexed = true;
		field.Update(pushChangesToLists);
	}

	public override void Upgrade()
	{
		base.Log.InfoTag(2467655u, string.Format(CultureInfo.InvariantCulture, "ENTER --  " + GetType().Name + "::Upgrade, site = {0}", new object[1] { Site.Url }));
		if (ShouldUpgrade())
		{
			base.Log.InfoTag(2467656u, "SiteAction: ShouldUpgrade() returned true, upgrade will be performed.");
			Upgrade(Site);
			if (ShouldUpgradeWebs())
			{
				base.Log.InfoTag(2467657u, "SiteAction: ShouldUpgradeWebs() returned true, iterating over the webs.");
				foreach (SPWeb allWeb in Site.AllWebs)
				{
					try
					{
						if (ShouldUpgradeWeb(allWeb))
						{
							base.Log.InfoTag(2467658u, string.Format(CultureInfo.InvariantCulture, "SiteAction: Upgrading web: {0}", new object[1] { allWeb.Url }));
							using SPSite sPSite = new SPSite(Site.ID);
							using SPWeb sPWeb2 = sPSite.OpenWeb(allWeb.ID);
							try
							{
								UpgradeWeb(sPWeb2);
							}
							catch (Exception exception)
							{
								base.Log.ErrorTag(2467659u, string.Format(CultureInfo.InvariantCulture, "SiteAction: UpgradeWeb failed for web: '{0}'", new object[1] { sPWeb2.Url }), exception);
								throw;
							}
						}
						else
						{
							base.Log.InfoTag(2467660u, string.Format(CultureInfo.InvariantCulture, "SiteAction: Skipping upgrade of web: {0}", new object[1] { allWeb.Url }));
						}
					}
					finally
					{
						allWeb.Close();
					}
				}
			}
		}
		else
		{
			base.Log.InfoTag(2467661u, "SiteAction: ShouldUpgrade() returned false, skip upgrade.");
		}
		if (Site.WebApplication is SPAdministrationWebApplication)
		{
			base.Log.InfoTag(2467662u, "SiteAction: This site is a Central Admin site, checking if upgrade needs to be done.");
			if (ShouldUpgradeCentralAdmin())
			{
				base.Log.InfoTag(2467663u, "SiteAction: ShouldUpgradeCentralAdmin() returned true, upgrade will be performed.");
				UpgradeCentralAdminSite(Site);
			}
		}
		base.Log.InfoTag(2467664u, string.Format(CultureInfo.InvariantCulture, "LEAVE --  " + GetType().Name + "::Upgrade, site = {0}", new object[1] { Site.Url }));
	}

	protected virtual void Upgrade(SPSite site)
	{
	}

	protected virtual void UpgradeWeb(SPWeb web)
	{
	}

	protected virtual void UpgradeCentralAdminSite(SPSite site)
	{
	}

	private bool TryGetListByUrl(SPWeb web, string listUrlName, out SPList list)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (string.IsNullOrEmpty(listUrlName))
		{
			throw new ArgumentNullException("listUrlName");
		}
		bool result = false;
		try
		{
			string strUrl = SearchFeaturesUtility.ConcatUrls(web.Url, listUrlName);
			list = web.GetList(strUrl);
			result = true;
		}
		catch (ArgumentException ex)
		{
			base.Log.InfoTag(2467665u, "TryGetListByUrl: ArgumentException when attempting get list from Url {0} {1}", listUrlName, ex.Message);
			list = null;
		}
		catch (SPException ex2)
		{
			base.Log.InfoTag(2467666u, "TryGetListByUrl: SPException when attempting get list from Url {0} {1}", listUrlName, ex2.Message);
			list = null;
		}
		catch (FileNotFoundException ex3)
		{
			base.Log.InfoTag(2467667u, "TryGetListByUrl: FileNotFoundException when attempting get list from Url {0} {1}", listUrlName, ex3.Message);
			list = null;
		}
		return result;
	}
}

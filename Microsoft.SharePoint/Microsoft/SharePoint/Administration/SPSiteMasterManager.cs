using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal class SPSiteMasterManager
{
	internal delegate void CodeToRunWithSpecialPrivileges();

	private SPContentDatabase ContentDatabase;

	private static readonly ExpFeatureId[] FlightsCheckedForFeatures = new ExpFeatureId[2]
	{
		ExpFeatureId.TwoPhaseFeatureActivationCallOut,
		ExpFeatureId.TwoPhaseFeatureActivationCallOutTaxonomy
	};

	public SPSiteMasterManager(SPContentDatabase cdb)
	{
		ContentDatabase = cdb;
	}

	internal SPSiteMaster RegisterSiteMaster(Guid siteId, string templateName, uint language, int compatibilityLevel, int featureDefHash, string featuresToActivateOnCopy)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSiteMasterManager.RegisterSiteMaster", TaggingUtilities.ReserveTag(6431878u), TaggingUtilities.ReserveTag(6431879u), TaggingUtilities.ReserveTag(6431880u));
		try
		{
			SPSiteMaster result = null;
			Guid? siteId2 = siteId;
			using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_RegisterSiteMaster(templateName, (int)language, compatibilityLevel, siteId2, featureDefHash, featuresToActivateOnCopy))
			{
				ContentDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
				if (sPSqlCommand.ReturnValue > 0)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7673114u), $"Existing SiteMaster record found in Database [{ContentDatabase.Name}] with SiteId [{siteId}], Template [{templateName}], Language [{language}]");
				}
				else
				{
					result = new SPSiteMaster(ContentDatabase, siteId, templateName, language, compatibilityLevel, featureDefHash, DateTime.UtcNow, featuresToActivateOnCopy);
					sPReliabilityMonitor.Success();
				}
			}
			return result;
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
	}

	internal SPSiteMaster GetSiteMaster(string templateName, uint language, int compatibilityLevel)
	{
		if (string.IsNullOrEmpty(templateName))
		{
			throw new ArgumentNullException("templateName");
		}
		SPSiteMaster sPSiteMaster = null;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSiteMasterManager.GetSiteMaster", TaggingUtilities.ReserveTag(6431881u), TaggingUtilities.ReserveTag(6431882u), TaggingUtilities.ReserveTag(6431883u));
		try
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetSiteMaster(templateName, (int)language, compatibilityLevel);
			using SqlDataReader sqlDataReader = ContentDatabase.SqlSession.ExecuteReader(sPSqlCommand);
			if (sqlDataReader.Read())
			{
				sPSiteMaster = new SPSiteMaster(ContentDatabase);
				sPSiteMaster.InitFromReader(sqlDataReader);
			}
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
		sPReliabilityMonitor.Success();
		return sPSiteMaster;
	}

	internal SPSiteMaster GetSiteMaster(Guid siteId)
	{
		SPSiteMaster sPSiteMaster = null;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSiteMasterManager.GetSiteMaster", TaggingUtilities.ReserveTag(6431884u), TaggingUtilities.ReserveTag(6431885u), TaggingUtilities.ReserveTag(6431886u));
		try
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetSiteMasterBySiteId(siteId);
			using SqlDataReader sqlDataReader = ContentDatabase.SqlSession.ExecuteReader(sPSqlCommand);
			if (sqlDataReader.Read())
			{
				sPSiteMaster = new SPSiteMaster(ContentDatabase);
				sPSiteMaster.InitFromReader(sqlDataReader);
			}
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
		sPReliabilityMonitor.Success();
		return sPSiteMaster;
	}

	internal IList<SPSiteMaster> GetSiteMasters()
	{
		IList<SPSiteMaster> list = new List<SPSiteMaster>();
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSiteMasterManager.GetSiteMasters", TaggingUtilities.ReserveTag(6431887u), TaggingUtilities.ReserveTag(6431888u), TaggingUtilities.ReserveTag(6431889u));
		try
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetSiteMasters();
			using SqlDataReader sqlDataReader = ContentDatabase.SqlSession.ExecuteReader(sPSqlCommand);
			while (sqlDataReader.Read())
			{
				SPSiteMaster sPSiteMaster = new SPSiteMaster(ContentDatabase);
				sPSiteMaster.InitFromReader(sqlDataReader);
				list.Add(sPSiteMaster);
			}
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
		sPReliabilityMonitor.Success();
		return list;
	}

	internal SPSiteMaster EnsureSiteMaster(string webTemplate, uint nLCID, int compatibilityLevel)
	{
		SPSiteMaster sm = null;
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSiteMasterManager.EnsureSiteMaster", TaggingUtilities.ReserveTag(6431890u), TaggingUtilities.ReserveTag(6431891u), TaggingUtilities.ReserveTag(6431892u)))
		{
			try
			{
				RunWithSpecialPrivileges(delegate
				{
					sm = GetSiteMaster(webTemplate, nLCID, compatibilityLevel);
					if (sm != null && !sm.IsValid())
					{
						ULS.SendTraceTag(6109320u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.Medium, "SiteMaster Invalid. Deleting site master with id [{0}], Template: [{1}], Database: [{2}], Language: [{3}]", sm.SiteId, sm.TemplateName, (sm.ContentDatabase == null) ? "null" : sm.ContentDatabase.Name, sm.Language);
						sm.Delete();
						sm = null;
					}
					if (sm == null)
					{
						sm = CreateNewSiteMaster(webTemplate, nLCID, compatibilityLevel);
					}
					else
					{
						SPFeatureActivationContext.Current.FeaturesToActivateOnCopy = sm.FeaturesToActivateOnCopy;
					}
				});
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure(ex);
				throw;
			}
			sPReliabilityMonitor.Success();
		}
		return sm;
	}

	internal SPSiteMaster CreateNewSiteMaster(string webTemplate, uint nLCID, int compatibilityLevel)
	{
		SPSite sPSite = null;
		SPSiteMaster sPSiteMaster = null;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSiteMasterManager.CreateNewSiteMaster", TaggingUtilities.ReserveTag(6431893u), TaggingUtilities.ReserveTag(6431894u), TaggingUtilities.ReserveTag(6431895u));
		try
		{
			sPSite = CreateSiteForMaster(webTemplate, nLCID, compatibilityLevel);
			AddSiteAsMaster(sPSite, webTemplate, nLCID, compatibilityLevel);
			sPSite.Dispose();
			sPSite = null;
			sPSiteMaster = GetSiteMaster(webTemplate, nLCID, compatibilityLevel);
			if (sPSiteMaster == null)
			{
				throw new SPException(SPResource.GetString("SiteMaster_CannotAcquireSiteMaster", webTemplate, nLCID, compatibilityLevel));
			}
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
		finally
		{
			if (sPSite != null)
			{
				sPSite.Delete();
				sPSite.Dispose();
			}
		}
		sPReliabilityMonitor.Success();
		return sPSiteMaster;
	}

	internal void AddSiteAsMaster(SPSite masterSite, string webTemplate, uint nLCID, int compatibilityLevel)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSiteMasterManager.AddSiteAsMaster", TaggingUtilities.ReserveTag(6431896u), TaggingUtilities.ReserveTag(6431897u), TaggingUtilities.ReserveTag(6431898u));
		try
		{
			int effectiveFeaturesHash = GetEffectiveFeaturesHash();
			ULS.SendTraceTag(8721298u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.Medium, "Registering site master. [SiteId={0}] [Template={1}] [Lcid={2}] [CompatibilityLevel={3}] [FeatureHash={4}]", masterSite.ID, webTemplate, nLCID, compatibilityLevel, effectiveFeaturesHash);
			RegisterSiteMaster(masterSite.ID, webTemplate, nLCID, compatibilityLevel, effectiveFeaturesHash, SPFeatureActivationContext.Current.FeaturesToActivateOnCopy.ToString());
			sPReliabilityMonitor.Success();
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
	}

	internal SPSite CreateSiteForMaster(string webTemplate, uint nLCID, int compatibilityLevel)
	{
		string text = string.Format(CultureInfo.CurrentCulture, "https://sitemaster-{0}", new object[1] { Guid.NewGuid().ToString() });
		SPSite sPSite = null;
		SPFarm local = SPFarm.Local;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSiteMasterManager.CreateSiteForMaster", TaggingUtilities.ReserveTag(6431900u), TaggingUtilities.ReserveTag(6431901u), TaggingUtilities.ReserveTag(6431902u));
		if (null == local)
		{
			Exception ex = new InvalidOperationException(SPResource.GetString("NoFarmObject"));
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6431903u), ex);
			throw ex;
		}
		try
		{
			SPAdministrationWebApplication instanceLocalToFarm = SPAdministrationWebApplication.GetInstanceLocalToFarm(ContentDatabase.Farm);
			SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
			sPSiteCollectionAddParameters.ContentDatabase = ContentDatabase;
			sPSiteCollectionAddParameters.SiteUrl = text;
			sPSiteCollectionAddParameters.LCID = nLCID;
			sPSiteCollectionAddParameters.CompatibilityLevel = compatibilityLevel;
			sPSiteCollectionAddParameters.WebTemplate = webTemplate;
			sPSiteCollectionAddParameters.OwnerLogin = instanceLocalToFarm.ApplicationPool.Username;
			sPSiteCollectionAddParameters.UseHostHeaderAsSiteName = true;
			sPSiteCollectionAddParameters.OverrideCompatibilityRestriction = !SPUtility.Block14ModeSite();
			sPSiteCollectionAddParameters.SiteSubscription = new SPSiteSubscription(null, SPSiteMaster.SiteMasterSubscriptionId, local);
			sPSiteCollectionAddParameters.CreatingSiteMaster = true;
			sPSite = ContentDatabase.Sites.Add(sPSiteCollectionAddParameters);
			sPSite.RootWeb.SetProperty("vti_sitemasterid", sPSite.ID.ToString("D"));
			sPSite.RootWeb.Provisioned = false;
			sPSite.RootWeb.Update();
			SPUser owner = sPSite.Owner;
			sPSite.Owner = sPSite.SystemAccount;
			sPSite.RootWeb.SiteUsers.RemoveByID(owner.ID);
			sPSite.WriteLocked = true;
		}
		catch (Exception ex2)
		{
			sPReliabilityMonitor.UnexpectedFailure($"Exception creating site {text}: {ex2.ToString()}");
			if (sPSite != null)
			{
				sPSite.Delete();
				sPSite.Dispose();
			}
			throw;
		}
		sPReliabilityMonitor.Success();
		return sPSite;
	}

	internal bool GetEffectiveCreateFromSiteMasterFlag(bool createFromMaster, string webTemplate, bool adAccountCreateMode, bool bCreatingSiteMaster, int CompatibilityLevel)
	{
		SPSiteMasterMode siteMasterMode = SPWebService.ContentService.SiteMasterMode;
		bool flag = SPWebService.ContentService.TemplatesEnabledForSiteMaster.Contains(new SPWebTemplateNameCompatibilityPair(webTemplate, CompatibilityLevel));
		bool flag2 = ContentDatabase.WebApplication is SPAdministrationWebApplication;
		string output = string.Format(CultureInfo.InvariantCulture, "Calculating effective CreateFromMaster flag, SiteMasterMode [{0}] Template[{1}] TemplateEnabled [{2}] CreateFromMaster [{3}] CreatingSiteMaster [{4}] DatabaseSupports [{5}] ADAccountCreateMode [{6}] AdminWebApp [{7}] CompatibilityLevel [{8}]", siteMasterMode.ToString(), webTemplate, flag, createFromMaster, bCreatingSiteMaster, true, adAccountCreateMode, flag2, CompatibilityLevel);
		ULS.SendTraceTag(3781470u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.Medium, output);
		if (bCreatingSiteMaster || flag2 || webTemplate == null || adAccountCreateMode)
		{
			return false;
		}
		if (siteMasterMode == SPSiteMasterMode.On && flag)
		{
			return createFromMaster;
		}
		return false;
	}

	internal void CopySiteFromSiteMaster(string siteUrl, Guid newSiteId, SPSiteCollectionAddParameters param)
	{
		SPSiteMaster sm = null;
		uint lCID = param.LCID;
		if (lCID == 0)
		{
			lCID = (uint)SPRegionalSettings.GlobalServerLanguage.LCID;
		}
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSiteMasterManager.CopySiteFromSiteMaster-EnsureSiteMaster", TaggingUtilities.ReserveTag(6431904u), TaggingUtilities.ReserveTag(6431905u), TaggingUtilities.ReserveTag(6431906u)))
		{
			try
			{
				sm = EnsureSiteMaster(param.WebTemplate, lCID, param.CompatibilityLevel);
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure($"Exception in EnsureSiteMaster {siteUrl} : {ex.ToString()}");
				throw;
			}
			sPReliabilityMonitor.Success();
		}
		using SPReliabilityMonitor sPReliabilityMonitor2 = new SPReliabilityMonitor("SPSiteMasterManager.CopySiteFromSiteMaster-Copy", TaggingUtilities.ReserveTag(6431907u), TaggingUtilities.ReserveTag(6431936u), TaggingUtilities.ReserveTag(6431937u));
		if (sm == null)
		{
			return;
		}
		try
		{
			RunWithSpecialPrivileges(delegate
			{
				using (SPSite sPSite = new SPSite(sm.SiteId))
				{
					sPSite.Copy(new SPSiteCopyParameters
					{
						NewSiteUrl = siteUrl,
						HostHeaderAsSiteName = param.UseHostHeaderAsSiteName,
						TargetDb = ContentDatabase,
						Snapshot = null,
						IgnoreSnapshot = true,
						NewSiteId = newSiteId,
						CopyingFromSiteMaster = true,
						DenyPermMaskGroupId = param.DenyPermMaskGroupId
					});
				}
				using (SPSite site = new SPSite(newSiteId))
				{
					UpdateSiteSettings(site, param);
				}
				using SPSite sPSite2 = new SPSite(newSiteId);
				UpdateRootWebProperties(sPSite2, param);
				ActivateFeatures(sm, sPSite2);
				sPSite2.ResetRootWeb();
				sPSite2.RootWeb.Provisioned = true;
				sPSite2.RootWeb.Update();
				sPSite2.UpdateValidationKey();
			});
			ULS.SendTraceTag(3781472u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.Medium, "Site is copied from site master, new site id {0}", newSiteId);
		}
		catch (Exception ex2)
		{
			sPReliabilityMonitor2.UnexpectedFailure($"Exception copying from site master {sm.SiteId} to url {siteUrl}: {ex2.ToString()}");
			throw;
		}
		sPReliabilityMonitor2.Success();
	}

	internal static int GetEffectiveFeaturesHash()
	{
		int num = SPFarm.Local.FeatureDefinitions.Hash;
		if (FlightsCheckedForFeatures != null && FlightsCheckedForFeatures.Length > 0)
		{
			bool flag = false;
			ExpFeatureId[] flightsCheckedForFeatures = FlightsCheckedForFeatures;
			foreach (ExpFeatureId expFeatureId in flightsCheckedForFeatures)
			{
				flag = false;
				if (DarkDeploymentUtility.TryGetIsFeatureEnabled(expFeatureId, null, Guid.Empty, out flag) && flag)
				{
					num ^= (int)expFeatureId;
				}
			}
		}
		return num;
	}

	private static void UpdateSiteSettings(SPSite site, SPSiteCollectionAddParameters param)
	{
		ULS.SendTraceTag(3781474u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.VerboseEx, "Updating site settings for the copied site {0}", site.ID);
		site.WriteLocked = false;
		if (param.ShareByEmailEnabled && !site.ShareByEmailEnabled)
		{
			site.ShareByEmailEnabled = true;
		}
		using (SPSiteAdministration sPSiteAdministration = new SPSiteAdministration(site.ID))
		{
			sPSiteAdministration.OwnerLoginName = param.OwnerLogin;
			if (!string.IsNullOrEmpty(param.SecondaryContactLogin))
			{
				sPSiteAdministration.SecondaryContactLoginName = param.SecondaryContactLogin;
			}
		}
		if (param.SiteSubscription != null)
		{
			param.SiteSubscription.Add(site);
		}
	}

	private static void UpdateRootWebProperties(SPSite site, SPSiteCollectionAddParameters param)
	{
		ULS.SendTraceTag(4571598u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.VerboseEx, "Updating site settings for the copied site {0}", site.ID);
		if (!string.IsNullOrEmpty(param.Title) || !string.IsNullOrEmpty(param.Description))
		{
			if (!string.IsNullOrEmpty(param.Title))
			{
				site.RootWeb.Title = param.Title;
			}
			if (!string.IsNullOrEmpty(param.Description))
			{
				site.RootWeb.Description = param.Description;
			}
		}
		site.RootWeb.Author = site.Owner;
		site.RootWeb.Update();
	}

	private static void ActivateFeatures(SPSiteMaster sm, SPSite site)
	{
		ULS.SendTraceTag(3781475u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.VerboseEx, "Activating features after site copy.");
		SPFeatureActivationContext.Current.ActivationPhase = SPFeatureActivationPhase.CopyingSiteFromSiteMaster;
		SPSecurity.RunAsUser(site.SystemAccount.UserToken, delegate
		{
			using SPSite sPSite = new SPSite(site.ID, site.SystemAccount.UserToken);
			foreach (SPFeatureActivationInfo item in sm.FeaturesToActivateOnCopy)
			{
				if (item.WebId == Guid.Empty)
				{
					ActivateFeature(sPSite.Features, item);
				}
				else
				{
					using SPWeb sPWeb = sPSite.OpenWeb(item.WebId);
					ActivateFeature(sPWeb.Features, item);
				}
			}
		});
	}

	private static void ActivateFeature(SPFeatureCollection collection, SPFeatureActivationInfo fai)
	{
		try
		{
			SPFeature sPFeature = collection[fai.FeatureId];
			if (sPFeature == null)
			{
				ULS.SendTraceTag(3781504u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.Medium, "Activating feature after site copy, FeatureId {0} WebId {1} FeatureProperties {2}", fai.FeatureId, fai.WebId, fai.FeatureProperties);
				SPFeaturePropertyCollection sPFeaturePropertyCollection = null;
				if (!string.IsNullOrEmpty(fai.FeatureProperties))
				{
					sPFeaturePropertyCollection = new SPFeaturePropertyCollection(null);
					sPFeaturePropertyCollection.BuildPropertyCollectionFromXml(fai.FeatureProperties);
				}
				collection.AddInternal(fai.FeatureId, null, sPFeaturePropertyCollection, force: false, fMarkOnly: false, SPFeatureDefinitionScope.Farm);
				return;
			}
			ULS.SendTraceTag(5574926u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.Medium, "Calling FeatureActivated for feature with ActivateOnSiteMaster Partial after site copy, FeatureId {0} WebId {1} FeatureProperties {2}", fai.FeatureId, fai.WebId, fai.FeatureProperties);
			using (new SPMonitoredScope("SPSiteMasterManager.ActivateFeature: Calling DoActivationCallout for FeatureId:  " + fai.FeatureId, 1000u, new SPSqlQueryCounter(), new SPCPUCycleCounter()))
			{
				sPFeature.DoActivationCallout(fActivate: true, fForce: false);
			}
		}
		catch (DuplicateNameException ex)
		{
			ULS.SendTraceTag(3781505u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.Verbose, "Feature was already activated, FeatureId {0} WebId {1}: {2}", fai.FeatureId, fai.WebId, ex.ToString());
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(3781506u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.Unexpected, "Exception activating feature after site copy, FeatureId {0} WebId {1}: {2}", fai.FeatureId, fai.WebId, ex2.ToString());
			throw;
		}
	}

	internal void RunWithSpecialPrivileges(CodeToRunWithSpecialPrivileges codeToRun)
	{
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using (new SPSecurity.SuppressFarmAdminCheckInScope())
			{
				using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.AddAndCustomizePages))
				{
					codeToRun();
				}
			}
		});
	}

	internal bool DoesSiteMasterExist(string templateName, uint language, int compatibilityLevel)
	{
		bool siteMasterExists = false;
		RunWithSpecialPrivileges(delegate
		{
			siteMasterExists = GetSiteMaster(templateName, language, compatibilityLevel)?.IsValid() ?? false;
		});
		return siteMasterExists;
	}
}

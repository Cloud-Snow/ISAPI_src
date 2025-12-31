using System;
using System.Data.SqlClient;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal class SPSiteMaster
{
	internal static readonly Guid SiteMasterSubscriptionId = new Guid("791f468c-f0a2-4aa8-a6fa-a7daf205c8a7");

	internal static readonly string[] DefaultTemplatesWithSiteMasterModeOn = new string[6]
	{
		new SPWebTemplateNameCompatibilityPair("SPSPERS#2", 15).ToString(),
		new SPWebTemplateNameCompatibilityPair("SPSPERS#6", 15).ToString(),
		new SPWebTemplateNameCompatibilityPair("SPSPERS#7", 15).ToString(),
		new SPWebTemplateNameCompatibilityPair("SPSPERS#8", 15).ToString(),
		new SPWebTemplateNameCompatibilityPair("SPSPERS#9", 15).ToString(),
		new SPWebTemplateNameCompatibilityPair("SPSPERS#10", 15).ToString()
	};

	private SPFeatureActivationInfoCollection m_faicol;

	private bool m_bIsDirty;

	private int m_featureDefHash;

	private DateTime m_lastValidationTime;

	private int m_hoursSinceLastInvalidation;

	public SPContentDatabase ContentDatabase { get; internal set; }

	public Guid SiteId { get; internal set; }

	public string TemplateName { get; internal set; }

	public uint Language { get; internal set; }

	public int CompatibilityLevel { get; internal set; }

	public SPFeatureActivationInfoCollection FeaturesToActivateOnCopy
	{
		get
		{
			if (m_faicol == null && !SPFeatureActivationInfoCollection.TryParse(FeaturesToActivateString, out m_faicol))
			{
				throw new InvalidOperationException("Invalid featuresToActivate string.");
			}
			return m_faicol;
		}
	}

	internal int FeatureDefHash
	{
		get
		{
			return m_featureDefHash;
		}
		set
		{
			m_featureDefHash = value;
			m_bIsDirty = true;
		}
	}

	internal DateTime LastValidationTime
	{
		get
		{
			return m_lastValidationTime;
		}
		set
		{
			m_lastValidationTime = value;
			m_bIsDirty = true;
		}
	}

	internal int HoursSinceLastValidation
	{
		get
		{
			if (ContentDatabase.SupportsSiteMasterInvalidationTimerJob)
			{
				return (DateTime.UtcNow - m_lastValidationTime).Hours;
			}
			return m_hoursSinceLastInvalidation;
		}
		private set
		{
			m_hoursSinceLastInvalidation = value;
		}
	}

	private string FeaturesToActivateString { get; set; }

	internal SPSiteMaster(SPContentDatabase db)
	{
		ContentDatabase = db;
	}

	internal SPSiteMaster(SPContentDatabase db, Guid siteId, string templateName, uint language, int compatibilityLevel, int featureDefHash, DateTime lastValidationTime, string featuresToActivateOnCopy)
	{
		ContentDatabase = db;
		SiteId = siteId;
		TemplateName = templateName;
		Language = language;
		CompatibilityLevel = compatibilityLevel;
		FeatureDefHash = featureDefHash;
		m_lastValidationTime = lastValidationTime;
		FeaturesToActivateString = featuresToActivateOnCopy;
	}

	internal void InitFromReader(SqlDataReader dr)
	{
		int num = 0;
		SiteId = (Guid)dr[num++];
		TemplateName = (string)dr[num++];
		Language = (uint)(int)dr[num++];
		CompatibilityLevel = (int)dr[num++];
		FeatureDefHash = (int)dr[num++];
		if (ContentDatabase.SupportsSiteMasterInvalidationTimerJob)
		{
			m_lastValidationTime = (DateTime)dr[num++];
		}
		else
		{
			m_hoursSinceLastInvalidation = (int)dr[num++];
		}
		FeaturesToActivateString = (string)dr[num++];
	}

	internal bool IsValid()
	{
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSiteMaster.IsValid", TaggingUtilities.ReserveTag(6431840u), TaggingUtilities.ReserveTag(6431841u), TaggingUtilities.ReserveTag(6431842u)))
		{
			try
			{
				using SPSite sPSite = new SPSite(SiteId);
				ULS.SendTraceTag(3781464u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.Verbose, "Site master validation. Id: [{0}], Url: [{1}] Template: [{2}], Database: [{3}], Language: [{4}], LastValidationTime: [{5}]", SiteId.ToString(), sPSite.Url, TemplateName, ContentDatabase.Name, Language, LastValidationTime.ToString("o"));
				if (sPSite.SiteSubscription == null || sPSite.SiteSubscription.Id != SiteMasterSubscriptionId)
				{
					ULS.SendTraceTag(3781463u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.Unexpected, "Site master has invalid subscription id [{1}]. Invalidating this site master. Id: [{0}], Url: [{2}], Template: [{3}], Database: [{4}], Language: [{5}]", SiteId.ToString(), (sPSite.SiteSubscription == null) ? "null" : sPSite.SiteSubscription.Id.ToString(), sPSite.Url, TemplateName, ContentDatabase.Name, Language);
					return false;
				}
				if (sPSite.NeedsUpgrade)
				{
					ULS.SendTraceTag(3781466u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.Medium, "Site master needs upgrade, SiteId: [{0}], Url: [{1}] Template: [{2}], Database: [{3}], Language: [{4}]", SiteId.ToString(), sPSite.Url, TemplateName, ContentDatabase.Name, Language);
					return false;
				}
				int num = 0;
				bool flag = DarkDeploymentUtility.TryGetIsFeatureEnabled(ExpFeatureId.SiteMasterInvalidationTimerJob, null, Guid.Empty, out flag) && flag;
				bool flag2 = DarkDeploymentUtility.TryGetIsFeatureEnabled(ExpFeatureId.SiteMasterInvalidationCache, null, Guid.Empty, out flag2) && flag2 && flag;
				if (HoursSinceLastValidation > SPWebService.ContentService.SiteMasterValidationIntervalInHours || !flag2 || !ContentDatabase.SupportsSiteMasterInvalidationTimerJob)
				{
					if (flag2 && ContentDatabase.SupportsSiteMasterInvalidationTimerJob)
					{
						ULS.SendTraceTag(6431843u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.High, "Master validation period expired. Check if the [{0}] timer job is running. SiteId: [{1}], Template: [{2}], Database: [{3}], Language: [{4}]", SPResource.GetString("SPSiteMasterInvalidationJobName"), SiteId.ToString(), TemplateName, ContentDatabase.Name, Language);
					}
					num = SPSiteMasterManager.GetEffectiveFeaturesHash();
					if (FeatureDefHash != num)
					{
						ULS.SendTraceTag(3781465u, ULSCat.msoulscat_WSS_SiteMaster, ULSTraceLevel.Medium, "Site master Hash does not match features Hash. SiteId: [{0}], stored: [{1}], computed: [{2}], Url: [{3}], Template: [{4}], Database: [{5}], Language: [{6}]", SiteId.ToString(), FeatureDefHash, num, sPSite.Url, TemplateName, ContentDatabase.Name, Language);
						return false;
					}
				}
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure(ex);
				throw;
			}
			sPReliabilityMonitor.Success();
		}
		return true;
	}

	internal void Delete()
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSiteMaster.Delete", TaggingUtilities.ReserveTag(6431872u), TaggingUtilities.ReserveTag(6431873u), TaggingUtilities.ReserveTag(6431874u));
		try
		{
			using SPSiteAdministration sPSiteAdministration = new SPSiteAdministration(SiteId);
			sPSiteAdministration.Delete();
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure($"Exception deleting site master with id {SiteId} on Content database {ContentDatabase.Name}: {ex.ToString()}");
			throw;
		}
		sPReliabilityMonitor.Success();
	}

	internal void Update()
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSiteMaster.Update", TaggingUtilities.ReserveTag(6431875u), TaggingUtilities.ReserveTag(6431876u), TaggingUtilities.ReserveTag(6431877u));
		if (!m_bIsDirty)
		{
			return;
		}
		try
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_UpdateSiteMaster(SiteId, FeatureDefHash, LastValidationTime);
			ContentDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
			if (sPSqlCommand.ReturnValue > 0)
			{
				throw new SPException(SPResource.GetString("SiteMaster_CannotAcquireSiteMaster", TemplateName, Language, CompatibilityLevel));
			}
			m_bIsDirty = false;
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
		sPReliabilityMonitor.Success();
	}
}

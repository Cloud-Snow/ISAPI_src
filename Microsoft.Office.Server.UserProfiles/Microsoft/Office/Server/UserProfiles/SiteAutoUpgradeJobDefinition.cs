using System;
using System.Collections.Generic;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.SiteHealth;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal abstract class SiteAutoUpgradeJobDefinition : SPFilteredSitesJobDefinition
{
	public const uint DefaultUpgradeWaitDays = 90u;

	private HashSet<int> installedLanguages;

	protected Dictionary<string, bool> subscriptionsDueToUpgrade = new Dictionary<string, bool>();

	protected abstract int TargetVersion { get; }

	protected abstract ExpFeatureId ExperimentFeatureId { get; }

	protected abstract int ExpectedTemplateId { get; }

	protected HashSet<int> InstalledLanguages
	{
		get
		{
			if (installedLanguages == null)
			{
				installedLanguages = GetInstalledLanguages(TargetVersion);
			}
			return installedLanguages;
		}
	}

	public SiteAutoUpgradeJobDefinition()
	{
	}

	public SiteAutoUpgradeJobDefinition(string jobName, SPWebApplication webApplication)
		: base(jobName, webApplication)
	{
	}

	public override void Execute(SPContentDatabase contentDatabase, SPJobState jobState)
	{
		VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
		IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExperimentFeatureId, new KeyValuePair<string, string>[0]);
		if (expFeature != null && expFeature.Enabled)
		{
			base.Execute(contentDatabase, jobState);
			return;
		}
		ULS.SendTraceTag(4761245u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping auto upgrade because experiment {0} is not enabled.", ExperimentFeatureId);
	}

	public override void ProcessSite(SPSite site, SPJobState jobState)
	{
		ULS.SendTraceTag(4761246u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Starting processing site {0} for autoupgrade", site.Url);
		try
		{
			if (ShouldV2VUpgradeSite(site, TargetVersion) && CanV2VUpgradeSite(site, TargetVersion, InstalledLanguages) && CustomUpgradeCheck(site) && CheckTemplate(site))
			{
				V2VUpgradeSiteWithHealthCheck(site, queueOnly: false, sendEmail: false);
				return;
			}
			ULS.SendTraceTag(4761247u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipped upgrade for site {0}", site.Url);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4761248u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Unexpected, "Failed to upgrade site {0}. Error: {1}", site.Url, ex.ToString());
		}
	}

	protected bool CheckTemplate(SPSite site)
	{
		if (site.RootWeb.WebTemplateId != ExpectedTemplateId)
		{
			ULS.SendTraceTag(4761249u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because it has a wrong template id. Expected: {1}. Actual: {2}", site.Url, ExpectedTemplateId, site.RootWeb.WebTemplateId);
			return false;
		}
		return true;
	}

	internal bool ShouldV2VUpgradeSite(SPSite site, int targetVersion)
	{
		if (site.CompatibilityLevel >= targetVersion)
		{
			ULS.SendTraceTag(4761250u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because it is already at or past the target upgrade version.", site.Url);
			return false;
		}
		SPSiteSubscription siteSubscription = site.SiteSubscription;
		if (siteSubscription == null)
		{
			ULS.SendTraceTag(4761251u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because subscription could not be retrieved.", site.Url);
			return false;
		}
		SPTimeZone timeZone = site.RootWeb.RegionalSettings.TimeZone;
		DateTime upgradeReminderDate = site.UpgradeReminderDate;
		if (DateTime.Compare(timeZone.UTCToLocalTime(DateTime.UtcNow), upgradeReminderDate) < 0)
		{
			ULS.SendTraceTag(4761281u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because the reminder date has been extended past now to {1}.", site.Url, upgradeReminderDate);
			return false;
		}
		if (site.UpgradeInfo != null && site.UpgradeInfo.UpgradeType == SPSiteUpgradeType.VersionUpgrade)
		{
			ULS.SendTraceTag(4761282u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because it has been already queued for upgrade, status is {1}.", site.Url, site.UpgradeInfo.Status);
			return false;
		}
		return true;
	}

	protected abstract bool CustomUpgradeCheck(SPSite site);

	internal bool CanV2VUpgradeSite(SPSite site, int targetVersion, HashSet<int> installedLanguages)
	{
		if (site.RootWeb == null)
		{
			ULS.SendTraceTag(4761283u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because no root web provisioned.", site.Url);
			return false;
		}
		if (site.ReadOnly || site.WriteLocked)
		{
			ULS.SendTraceTag(4761284u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because site is read only or write locked.", site.Url);
			return false;
		}
		if (!site.AllowSelfServiceUpgrade)
		{
			ULS.SendTraceTag(4761285u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because !AllowSelfServiceUpgrade.", site.Url);
			return false;
		}
		if (!site.CanUpgrade)
		{
			ULS.SendTraceTag(4761286u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because !CanUpgrade.", site.Url);
			return false;
		}
		if (!site.NeedsUpgradeByType(versionUpgrade: true, recursive: false))
		{
			ULS.SendTraceTag(4761287u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because !NeedsUpgrade.", site.Url);
			return false;
		}
		int num = checked((int)site.RootWeb.Language);
		if (installedLanguages == null || !installedLanguages.Contains(num))
		{
			ULS.SendTraceTag(4761288u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because langauge pack is not installed for {1}.", site.Url, num);
			return false;
		}
		return true;
	}

	private static bool PerformPersonalSiteHealthCheck(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		checked
		{
			using (new SPMonitoredScope("PerformPersonalSiteHealthCheck " + site.Url))
			{
				int num = 0;
				int num2 = 0;
				string url = site.Url;
				SPSiteHealthChecker sPSiteHealthChecker = new SPSiteHealthChecker(site);
				IList<SPSiteHealthRule> rules = sPSiteHealthChecker.Rules;
				foreach (SPSiteHealthRule item in rules)
				{
					SPSiteHealthResult sPSiteHealthResult = item.Test();
					if (sPSiteHealthResult.Status != SPSiteHealthStatusType.Passed)
					{
						if (sPSiteHealthResult.Status == SPSiteHealthStatusType.FailedError)
						{
							num++;
						}
						StringBuilder stringBuilder = new StringBuilder();
						stringBuilder.Append("Health check failed for rule ");
						stringBuilder.Append(item.ToString());
						stringBuilder.Append("for site ");
						stringBuilder.Append(url);
						stringBuilder.Append(". ");
						if (item.IsRepairable)
						{
							stringBuilder.Append("This health rule failure IS repairable by the user. ");
						}
						else
						{
							stringBuilder.Append("This health rule failure IS NOT repairable by the user. ");
						}
						ULS.SendTraceTag(4761289u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, stringBuilder.ToString());
					}
					num2++;
				}
				StringBuilder stringBuilder2 = new StringBuilder();
				stringBuilder2.Append("Processed ");
				stringBuilder2.Append(num2);
				stringBuilder2.Append(" for site ");
				stringBuilder2.Append(url);
				stringBuilder2.Append(" of which ");
				stringBuilder2.Append(num2 - num);
				stringBuilder2.Append(" rules passed and ");
				stringBuilder2.Append(num);
				stringBuilder2.Append(" rules failed.");
				ULS.SendTraceTag(4761290u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, stringBuilder2.ToString());
				return 0 == num;
			}
		}
	}

	internal static void V2VUpgradeSiteWithHealthCheck(SPSite site, bool queueOnly, bool sendEmail)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (PerformPersonalSiteHealthCheck(site))
		{
			site.QueueForNightlyVersionUpgrade(sendEmail: false);
			ULS.SendTraceTag(4761291u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Queued site for upgrade: {0}. Template:{1}. Subscription:{2}", site.Url, site.RootWeb.WebTemplateId, site.SiteSubscription.Id.ToString());
		}
		else
		{
			ULS.SendTraceTag(4761292u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.High, "Skipping upgrade of site {0} because one or more health checks failed. Deferring next attempt.", site.Url);
			site.ExtendUpgradeReminderDate();
		}
	}

	internal static HashSet<int> GetInstalledLanguages(int targetVersion)
	{
		HashSet<int> hashSet = new HashSet<int>();
		SPLanguageCollection globalInstalledLanguages = SPLanguageSettings.GetGlobalInstalledLanguages(targetVersion);
		foreach (SPLanguage item in globalInstalledLanguages)
		{
			hashSet.Add(item.LCID);
		}
		return hashSet;
	}
}

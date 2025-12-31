using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;

namespace Microsoft.Office.Server.UserProfiles;

internal sealed class MySitesAutoUpgradeJobDefinition : Microsoft.Office.Server.UserProfiles.SiteAutoUpgradeJobDefinition
{
	internal const string JobName = "MySitesAutoUpgrade";

	internal const string DefaultSchedule = "daily between 00:00:00 and 02:00:00";

	internal const int MySitesTemplateId = 21;

	internal const int MySitesHostTemplateId = 54;

	private static readonly Guid MySitesFeatureId = new Guid("F661430E-C155-438e-A7C6-C68648F1B119");

	private Dictionary<string, int> subscriptionHostCompLevel = new Dictionary<string, int>();

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_upaProxy;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy
	{
		get
		{
			if (m_upaProxy == null)
			{
				m_upaProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(base.WebApplication);
			}
			return m_upaProxy;
		}
	}

	protected override int TargetVersion => 15;

	protected override ExpFeatureId ExperimentFeatureId => ExpFeatureId.MySitesAutoUpgrade;

	protected override int ExpectedTemplateId => 21;

	protected override Guid FeatureId => MySitesFeatureId;

	public override string DisplayName => StringResourceManager.GetString("MySites_AutoUpgrade_Job");

	public override string Description => StringResourceManager.GetString("MySites_AutoUpgrade_Description");

	public MySitesAutoUpgradeJobDefinition()
	{
	}

	public MySitesAutoUpgradeJobDefinition(SPWebApplication webApplication)
		: base("MySitesAutoUpgrade", webApplication)
	{
	}

	protected override bool CustomUpgradeCheck(SPSite site)
	{
		SPSiteSubscription siteSubscription = site.SiteSubscription;
		string key = siteSubscription.Id.ToString();
		int num = 0;
		if (subscriptionHostCompLevel.ContainsKey(key))
		{
			num = subscriptionHostCompLevel[key];
		}
		else
		{
			string mySitePortalUrl = upaProxy.GetMySitePortalUrl(SPUrlZone.Default, siteSubscription.Id.Id);
			if (!string.IsNullOrEmpty(mySitePortalUrl))
			{
				using SPSite sPSite = new SPSite(mySitePortalUrl);
				if (sPSite != null && sPSite.RootWeb.WebTemplateId == 54)
				{
					num = sPSite.CompatibilityLevel;
					subscriptionHostCompLevel.Add(key, num);
				}
			}
		}
		if (num == 0)
		{
			ULS.SendTraceTag(4761294u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because no my sites host is found.", site.Url);
			return false;
		}
		if (num < TargetVersion)
		{
			ULS.SendTraceTag(4761295u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because host is not upgraded yet.", site.Url);
			return false;
		}
		return true;
	}
}

using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;

namespace Microsoft.Office.Server.UserProfiles;

internal sealed class MySiteHostAutoUpgradeJobDefinition : Microsoft.Office.Server.UserProfiles.SiteAutoUpgradeJobDefinition
{
	internal const string JobName = "MySiteHostAutoUpgrade";

	internal const string DefaultSchedule = "daily between 22:00:00 and 23:59:00";

	internal const int MySitesHostTemplateId = 54;

	private static readonly Guid MySiteHostFeatureId = new Guid("49571CD1-B6A1-43a3-BF75-955ACC79C8D8");

	protected override int TargetVersion => 15;

	protected override ExpFeatureId ExperimentFeatureId => ExpFeatureId.MySiteHostAutoUpgrade;

	protected override int ExpectedTemplateId => 54;

	protected override Guid FeatureId => MySiteHostFeatureId;

	public override string DisplayName => StringResourceManager.GetString("MySite_HostAutoUpgrade_Job");

	public override string Description => StringResourceManager.GetString("MySite_HostAutoUpgrade_Description");

	public MySiteHostAutoUpgradeJobDefinition()
	{
	}

	public MySiteHostAutoUpgradeJobDefinition(SPWebApplication webApplication)
		: base("MySiteHostAutoUpgrade", webApplication)
	{
	}

	protected override bool CustomUpgradeCheck(SPSite site)
	{
		if (!FileReplaceCheck(site))
		{
			ULS.SendTraceTag(4761293u, ULSCat.msoulscat_SPS_PersonalSiteUpgrade, ULSTraceLevel.Medium, "Skipping upgrade of site {0} because one or more default files were replaced.", site.Url);
			return false;
		}
		return true;
	}

	public static bool FileReplaceCheck(SPSite site)
	{
		string[] array = new string[4] { "default.aspx", "organizationview.aspx", "person.aspx", "personcontent.aspx" };
		string[] array2 = array;
		foreach (string strUrl in array2)
		{
			SPFile file = site.RootWeb.GetFile(strUrl);
			if (file == null || !file.Exists || file.CustomizedPageStatus == SPCustomizedPageStatus.None)
			{
				return false;
			}
		}
		return true;
	}
}

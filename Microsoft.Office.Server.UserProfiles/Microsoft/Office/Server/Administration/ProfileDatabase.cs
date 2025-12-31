using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Administration;

[Guid("9FE1A909-6DBE-4a57-BB63-C2E9AE14153F")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class ProfileDatabase : Microsoft.Office.Server.Administration.BaseDatabase
{
	[Persisted]
	private bool m_AudienceRulesNeedUpgrade;

	[Persisted]
	private bool m_PromoteNewsFeedEnabledSetting;

	[Persisted]
	private bool m_UpaSchemaEnabled;

	private bool m_UpaSchemaEnabledSet;

	internal bool AudienceRulesNeedUpgrade
	{
		get
		{
			return m_AudienceRulesNeedUpgrade;
		}
		set
		{
			m_AudienceRulesNeedUpgrade = value;
		}
	}

	internal bool PromoteNewsFeedEnabledSetting
	{
		get
		{
			return m_PromoteNewsFeedEnabledSetting;
		}
		set
		{
			m_PromoteNewsFeedEnabledSetting = value;
		}
	}

	internal bool UpaSchemaEnabled
	{
		get
		{
			if (!m_UpaSchemaEnabled && !m_UpaSchemaEnabledSet)
			{
				SqlDatabaseManager sqlDatabaseManager = SqlDatabaseManager.FromConnectionString(base.DatabaseConnectionString);
				m_UpaSchemaEnabled = sqlDatabaseManager.ExistsTable("PersonalSite", "upa");
				m_UpaSchemaEnabledSet = true;
			}
			return m_UpaSchemaEnabled;
		}
		set
		{
			m_UpaSchemaEnabledSet = true;
			m_UpaSchemaEnabled = value;
		}
	}

	public ProfileDatabase()
	{
	}

	internal ProfileDatabase(SPDatabaseParameters parameters)
		: base(parameters)
	{
	}

	public override void Provision()
	{
		if (base.Status == SPObjectStatus.Online)
		{
			return;
		}
		if (SPObjectStatus.Provisioning != base.Status)
		{
			base.Status = SPObjectStatus.Provisioning;
			Update();
		}
		SqlDatabaseManager sqlDatabaseManager = SqlDatabaseManager.FromConnectionString(base.DatabaseConnectionString);
		if (!sqlDatabaseManager.Exists || sqlDatabaseManager.IsEmpty)
		{
			ULS.SendTraceTag(942762552u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Starting schema provisioning of ProfileDatabase '{0}'", base.Name);
			Dictionary<DatabaseOptions, bool> dictionary = new Dictionary<DatabaseOptions, bool>(3);
			dictionary.Add(DatabaseOptions.AutoClose, value: false);
			dictionary.Add(DatabaseOptions.ArithAbort, value: true);
			dictionary.Add(DatabaseOptions.TruncLogOnChkpt, value: true);
			SPDatabase.Provision(base.DatabaseConnectionString, Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ProfileDatabaseProvisioningScriptPath, dictionary);
			NeedsUpgrade = false;
			UpaSchemaEnabled = true;
			ULS.SendTraceTag(942762553u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Finished schema provisioning of ProfileDatabase '{0}'", base.Name);
		}
		else
		{
			ULS.SendTraceTag(942762593u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Starting schema evaluation of existing ProfileDatabase '{0}'", base.Name);
			if (sqlDatabaseManager.ExistsTable("PersonalSite"))
			{
				ULS.SendTraceTag(6391385u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileDatabase '{0}' is using default schema.", base.Name);
				UpaSchemaEnabled = false;
			}
			else
			{
				if (!sqlDatabaseManager.ExistsTable("PersonalSite", "upa"))
				{
					throw new SPDatabaseException(StringResourceManager.GetString("InvalidProfileDatabase"));
				}
				ULS.SendTraceTag(6391386u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileDatabase '{0}' is using UPA schema.", base.Name);
				UpaSchemaEnabled = true;
			}
			if (NeedsUpgrade && !base.ShouldDeferUpgradeActions && !base.ShouldSkipUpgradeForHigherSchemaVersion)
			{
				NeedsUpgrade = true;
				ULS.SendTraceTag(942762594u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Finished schema evaluation of existing ProfileDatabase '{0}'", base.Name);
				if (!SPManager.PeekIsUpgradeRunning())
				{
					SPManager.Instance.RunUpgradeSession(this, bRecursive: false);
				}
				else
				{
					Upgrade();
				}
				AudienceRulesNeedUpgrade = true;
			}
		}
		base.Status = SPObjectStatus.Online;
		Update();
	}
}

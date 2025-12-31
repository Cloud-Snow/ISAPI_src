using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Administration;

[Guid("383C3978-3A59-49f3-AA36-22455E51A476")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SocialDatabase : Microsoft.Office.Server.Administration.BaseDatabase
{
	public SocialDatabase()
	{
	}

	internal SocialDatabase(SPDatabaseParameters parameters)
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
			ULS.SendTraceTag(942762595u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "Starting schema provisioning of SocialDatabase '{0}'", base.Name);
			Dictionary<DatabaseOptions, bool> dictionary = new Dictionary<DatabaseOptions, bool>(3);
			dictionary.Add(DatabaseOptions.AutoClose, value: false);
			dictionary.Add(DatabaseOptions.ArithAbort, value: true);
			dictionary.Add(DatabaseOptions.TruncLogOnChkpt, value: true);
			SPDatabase.Provision(base.DatabaseConnectionString, SPUtility.GetCurrentGenericSetupPath("Template\\SQL\\SPS\\SocialSRP.sql"), dictionary);
			NeedsUpgrade = false;
			ULS.SendTraceTag(942762596u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "Finished schema provisioning of SocialDatabase '{0}'", base.Name);
		}
		else
		{
			ULS.SendTraceTag(942762597u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "Starting schema evaluation of existing SocialDatabase '{0}'", base.Name);
			if (!sqlDatabaseManager.ExistsTable("SocialTags"))
			{
				throw new SPDatabaseException(StringResourceManager.GetString("InvalidSocialDatabase"));
			}
			if (NeedsUpgrade && !base.ShouldDeferUpgradeActions && !base.ShouldSkipUpgradeForHigherSchemaVersion)
			{
				NeedsUpgrade = true;
				ULS.SendTraceTag(942762598u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "Finished schema evaluation of existing SocialDatabase '{0}'", base.Name);
				if (!SPManager.PeekIsUpgradeRunning())
				{
					SPManager.Instance.RunUpgradeSession(this, bRecursive: false);
				}
				else
				{
					Upgrade();
				}
			}
		}
		base.Status = SPObjectStatus.Online;
		Update();
	}
}

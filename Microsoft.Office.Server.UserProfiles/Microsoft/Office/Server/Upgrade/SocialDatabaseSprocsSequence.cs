using System;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Upgrade.SocialDatabaseSprocsAction))]
[BackwardsCompatibleSchemaVersion("4.0.0.0")]
[Guid("F1CF29C5-1500-4605-8F26-7CDE73582DF6")]
[Phase(1)]
[TargetSchemaVersion("16.0.0.0")]
[TargetUpgradableObject(typeof(Microsoft.Office.Server.Administration.SocialDatabase))]
internal sealed class SocialDatabaseSprocsSequence : SPDatabaseSprocsSequence
{
	protected override string SqlFilePath => Path.Combine(Microsoft.Office.Server.Upgrade.BaseDatabaseSequence.SqlScriptPath, "socialsrp.sql");

	protected override string DatabaseConnectionString
	{
		get
		{
			Microsoft.Office.Server.Administration.SocialDatabase socialDatabase = base.UpgradableObject as Microsoft.Office.Server.Administration.SocialDatabase;
			return socialDatabase.DatabaseConnectionString;
		}
	}

	public override Version TargetBuildVersion => Microsoft.Office.Server.Upgrade.BaseDatabaseSequence.ExecutingAssemblyVersion;
}

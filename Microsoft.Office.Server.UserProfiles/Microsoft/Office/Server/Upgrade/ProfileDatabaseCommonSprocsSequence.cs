using System;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseSprocsAction))]
[BackwardsCompatibleSchemaVersion("4.0.0.0")]
[Guid("603A5912-9C7E-4D55-B8E6-26346798E6D2")]
[Phase(1)]
[TargetSchemaVersion("16.0.7.0")]
[TargetUpgradableObject(typeof(Microsoft.Office.Server.Administration.ProfileDatabase))]
internal sealed class ProfileDatabaseCommonSprocsSequence : SPDatabaseSprocsSequence
{
	protected override string SqlFilePath => Path.Combine(Microsoft.Office.Server.Upgrade.BaseDatabaseSequence.SqlScriptPath, "profilesrp_c.sql");

	protected override string DatabaseConnectionString
	{
		get
		{
			Microsoft.Office.Server.Administration.ProfileDatabase profileDatabase = base.UpgradableObject as Microsoft.Office.Server.Administration.ProfileDatabase;
			return profileDatabase.DatabaseConnectionString;
		}
	}

	public override Version TargetBuildVersion => Microsoft.Office.Server.Upgrade.BaseDatabaseSequence.ExecutingAssemblyVersion;
}

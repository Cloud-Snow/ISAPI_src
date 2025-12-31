using System;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseSprocsAction))]
[BackwardsCompatibleSchemaVersion("4.0.0.0")]
[Guid("EA3A4612-BA8F-4752-8FAD-6F824E86E437")]
[Phase(1)]
[TargetSchemaVersion("16.0.6.0")]
[TargetUpgradableObject(typeof(Microsoft.Office.Server.Administration.ProfileDatabase))]
internal sealed class ProfileDatabaseNewSprocsSequence : SPDatabaseSprocsSequence
{
	protected override string SqlFilePath => Path.Combine(Microsoft.Office.Server.Upgrade.BaseDatabaseSequence.SqlScriptPath, "profilesrp_n.sql");

	protected override string SchemaName => "upa";

	protected override Guid StoredProcedureChecksumId1 => new Guid("02F8C9DD-DB95-4AFF-9E2A-D059C900E156");

	protected override Guid StoredProcedureChecksumId2 => new Guid("E1BC7BF3-5535-42C3-B2C0-DD1D2846A706");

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

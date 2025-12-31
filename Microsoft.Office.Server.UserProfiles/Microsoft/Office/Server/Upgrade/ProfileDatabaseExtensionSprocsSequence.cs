using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseExtensionSprocsAction))]
[BackwardsCompatibleSchemaVersion("4.0.0.0")]
[ContentDatabaseExtension(typeof(ProfileDatabaseExtension))]
[Guid("31f00a73-0d05-41f2-a4f3-095ad2fb8ef7")]
[Phase(102)]
[TargetSchemaVersion("16.0.1.0")]
[TargetUpgradableObject(typeof(SPContentDatabase))]
internal sealed class ProfileDatabaseExtensionSprocsSequence : SPDatabaseSprocsSequence
{
	private static readonly Guid storedProcedureCheckSumId1 = new Guid("b0ec1348-f740-4cc7-a65f-0bf1a83a9dda");

	private static readonly Guid storedProcedureCheckSumId2 = new Guid("b0ec1348-f740-4cc7-a65f-0bf1a83a9ddb");

	protected override string SqlFilePath => ProfileDatabaseExtension.SqlScriptFilePath;

	protected override string SchemaName => "upa";

	protected override string DatabaseConnectionString
	{
		get
		{
			string databaseConnectionString = base.Database.DatabaseConnectionString;
			if (databaseConnectionString == null)
			{
				string text = "Could not detect any database connection string";
				base.Log.ErrorTag(7878219u, text);
				throw new SPUpgradeException(text);
			}
			return databaseConnectionString;
		}
	}

	public override Version TargetBuildVersion => Microsoft.Office.Server.Upgrade.BaseDatabaseSequence.ExecutingAssemblyVersion;

	protected override Guid StoredProcedureChecksumId1 => storedProcedureCheckSumId1;

	protected override Guid StoredProcedureChecksumId2 => storedProcedureCheckSumId2;
}

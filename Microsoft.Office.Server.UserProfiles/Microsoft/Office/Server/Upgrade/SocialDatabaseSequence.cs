using System;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Upgrade.SocialDatabaseAction))]
[BackwardsCompatibleSchemaVersion("14.0.21.0")]
[Guid("75F23255-50C2-41cd-93BF-D3B3A81E1FB6")]
[Phase(0)]
[TargetSchemaVersion("15.0.1.0")]
[TargetUpgradableObject(typeof(Microsoft.Office.Server.Administration.SocialDatabase))]
internal class SocialDatabaseSequence : Microsoft.Office.Server.Upgrade.BaseDatabaseSequence
{
	private static readonly Version LastVersionWithLegacyBehavior = new Version(15, 0, 1, 0);

	private Microsoft.Office.Server.Administration.SocialDatabase SocialDatabase => base.UpgradableObject as Microsoft.Office.Server.Administration.SocialDatabase;

	protected override string DatabaseConnectionString => SocialDatabase.DatabaseConnectionString;

	private SqlSession SqlSession => SocialDatabase.SqlSession;

	public override void PreUpgrade()
	{
		Version version = new Version("14.0.21.0");
		if (base.BackwardsCompatibleSchemaVersion != version)
		{
			string text = "SocialDatabase BackwardsCompatibleSchemaVersion has not been properly maintained!";
			base.Log.ErrorTag(2467722u, text);
			throw new SPUpgradeCompatibilityException(text);
		}
		base.PreUpgrade();
	}

	internal void RevokeRolesPermissionsForSocialDatabase()
	{
		using SqlCommand sqlCommand = new SqlCommand(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.RevokeRolesPermissionsForSocialDatabase);
		sqlCommand.CommandType = CommandType.Text;
		SqlSession.ExecuteNonQuery(sqlCommand);
	}

	public override void Upgrade()
	{
		Version schemaVersion = base.SchemaVersion;
		if (schemaVersion < LastVersionWithLegacyBehavior)
		{
			base.Log.DebugTag(2467723u, "Dropping stored procedures.");
			SqlSession.ExecuteScript(Path.Combine(Microsoft.Office.Server.Upgrade.BaseDatabaseSequence.SqlScriptPath, "drop_procs.sql"));
			base.Log.DebugTag(2467724u, "Done dropping stored procedures.");
			base.Log.DebugTag(2913570u, "Revoking roles' permissions.");
			RevokeRolesPermissionsForSocialDatabase();
			RevokeRolesPermissions();
			base.Log.DebugTag(2913571u, "Done revoking roles' permissions.");
		}
		base.Upgrade();
		if (schemaVersion < LastVersionWithLegacyBehavior)
		{
			base.Log.DebugTag(2467727u, "Executing database object restore script.");
			SqlSession.ExecuteScript(Path.Combine(Microsoft.Office.Server.Upgrade.BaseDatabaseSequence.SqlScriptPath, "SOCIALUP.SQL"));
			base.Log.DebugTag(2467728u, "Finished executing database object restore script.");
		}
	}

	public override void PostUpgrade()
	{
		base.PostUpgrade();
		base.Log.DebugTag(2467729u, "Dropping db_owner role member.");
		DropRoleMemberOfDBOwner();
		base.Log.DebugTag(2467730u, "Done dropping db_owner role member.");
	}
}

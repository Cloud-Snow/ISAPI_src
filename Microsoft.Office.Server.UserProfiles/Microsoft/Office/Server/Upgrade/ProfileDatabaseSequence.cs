using System;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[ActionBaseType(typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseAction))]
[BackwardsCompatibleSchemaVersion("14.0.82.0")]
[Guid("7BF55A1B-46F9-4F64-AA47-D5634B3D7EB0")]
[Phase(0)]
[TargetSchemaVersion("16.0.9.0")]
[TargetUpgradableObject(typeof(Microsoft.Office.Server.Administration.ProfileDatabase))]
internal class ProfileDatabaseSequence : Microsoft.Office.Server.Upgrade.BaseDatabaseSequence
{
	internal const string TargetSchemaVersionString = "16.0.9.0";

	private static readonly Version O15RTMSchemaVersion = new Version(15, 0, 95, 0);

	private Microsoft.Office.Server.Administration.ProfileDatabase ProfileDatabase => base.UpgradableObject as Microsoft.Office.Server.Administration.ProfileDatabase;

	protected override string DatabaseConnectionString => ProfileDatabase.DatabaseConnectionString;

	private SqlSession SqlSession => ProfileDatabase.SqlSession;

	public override void PreUpgrade()
	{
		Version version = new Version("14.0.82.0");
		if (base.BackwardsCompatibleSchemaVersion != version)
		{
			string text = "ProfileDatabase BackwardsCompatibleSchemaVersion has not been properly maintained!";
			base.Log.ErrorTag(2467713u, text);
			throw new SPUpgradeCompatibilityException(text);
		}
		base.PreUpgrade();
	}

	public override void Upgrade()
	{
		Version schemaVersion = base.SchemaVersion;
		if (schemaVersion < O15RTMSchemaVersion)
		{
			base.Log.DebugTag(2467714u, "Dropping stored procedures.");
			SqlSession.ExecuteScript(Path.Combine(Microsoft.Office.Server.Upgrade.BaseDatabaseSequence.SqlScriptPath, "drop_procs.sql"));
			base.Log.DebugTag(2467715u, "Done dropping stored procedures.");
			base.Log.DebugTag(2467716u, "Revoking roles' permissions.");
			RevokeRolesPermissionsForProfileDatabase();
			RevokeRolesPermissions();
			base.Log.DebugTag(2467717u, "Done revoking roles' permissions.");
		}
		base.Upgrade();
	}

	internal void RevokeRolesPermissionsForProfileDatabase()
	{
		using SqlCommand sqlCommand = new SqlCommand("\r\n            IF  EXISTS (SELECT TOP 1 1 FROM sys.database_principals WHERE name = N'SPDataAccess' AND type = 'R')\r\n            BEGIN\r\n                DECLARE @objname sysname, @objtype NVARCHAR(max), @datatype NVARCHAR(max), @query NVARCHAR(max)\r\n                -- Revoke INSERT, DELETE, UPDATE, ALTER on all SharePoint tables\r\n                DECLARE c CURSOR LOCAL FAST_FORWARD FOR\r\n                    SELECT TABLE_NAME\r\n                    FROM INFORMATION_SCHEMA.TABLES\r\n                    WHERE TABLE_SCHEMA = 'DBO'\r\n                    AND TABLE_TYPE='BASE TABLE'\r\n\r\n                OPEN c\r\n                WHILE 1 = 1\r\n                BEGIN\r\n                    FETCH NEXT FROM c INTO @objname\r\n                    IF @@FETCH_STATUS = -1\r\n                        BREAK\r\n                    IF @@FETCH_STATUS = 0\r\n                    BEGIN\r\n                        SET @query = 'REVOKE INSERT, DELETE, UPDATE, ALTER ON [dbo].' + quotename(@objname) + ' FROM [SPDataAccess]'\r\n\r\n                        EXEC sp_executesql @query\r\n                    END\r\n                END\r\n                CLOSE c\r\n                DEALLOCATE c\r\n\r\n                -- Revoke create table permission\r\n                REVOKE CREATE TABLE FROM [SPDataAccess]\r\n\r\n                -- Revoke alter on schema dbo\r\n                Revoke ALTER ON SCHEMA::DBO From [SPDataAccess]\r\n            END\r\n        ");
		sqlCommand.CommandType = CommandType.Text;
		SqlSession.ExecuteNonQuery(sqlCommand);
	}

	public override void PostUpgrade()
	{
		base.PostUpgrade();
		base.Log.DebugTag(2467720u, "Dropping db_owner role member.");
		DropRoleMemberOfDBOwner();
		base.Log.DebugTag(2467721u, "Done dropping db_owner role member.");
	}
}

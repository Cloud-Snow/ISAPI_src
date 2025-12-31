using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using Microsoft.Office.Server.Data;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class SearchDatabaseRoleManager
{
	public static class RoleNames
	{
		public static readonly string DBOwner = "db_owner";

		public static readonly string SPSearchDBAdmin = "SPSearchDBAdmin";
	}

	private static class Scripts
	{
		public const string Format_AddRoleScript_EnsureRoleCreated = "\r\nIF NOT EXISTS (SELECT * FROM sys.database_principals WHERE name = N'{0}' AND type = 'R')\r\n     CREATE ROLE [{0}]\r\n";

		public static readonly string Format_AddRoleScript_RoleName = "\r\n-- Drop existing role members\r\nIF  EXISTS (SELECT * FROM sys.database_principals WHERE name = N'{0}' AND type = 'R')\r\nBegin\r\n    DECLARE @RoleMemberName sysname\r\n    DECLARE Member_Cursor CURSOR FOR\r\n    SELECT [name]\r\n    FROM sys.database_principals \r\n    WHERE\r\n        principal_id IN\r\n        ( \r\n            SELECT member_principal_id \r\n            from sys.database_role_members \r\n            where role_principal_id in (\r\n            select principal_id\r\n            FROM sys.database_principals where [name] = N'{0}'  AND type = 'R' ))\r\n\r\n    OPEN Member_Cursor;\r\n\r\n    FETCH NEXT FROM Member_Cursor\r\n    into @RoleMemberName\r\n\r\n    WHILE @@FETCH_STATUS = 0\r\n    BEGIN\r\n\r\n        exec sp_droprolemember @rolename=N'{0}', @membername= @RoleMemberName\r\n\r\n        FETCH NEXT FROM Member_Cursor\r\n        into @RoleMemberName\r\n    END;\r\n\r\n    CLOSE Member_Cursor;\r\n    DEALLOCATE Member_Cursor;\r\nEnd\r\n\r\n-- Drop/Create role\r\nIF  EXISTS (SELECT * FROM sys.database_principals WHERE name = N'{0}' AND type = 'R')\r\nDROP ROLE [{0}]\r\nCREATE ROLE [{0}]\r\n";

		public static readonly string Format_SetSprocPermissionsScript_Permissions_RoleName = "\r\n\r\nDECLARE @objname sysname\r\nDECLARE @objtype NVARCHAR(max)\r\nDECLARE @datatype NVARCHAR(max)\r\nDECLARE @query NVARCHAR(max)\r\n\r\nDECLARE @num int\r\nDECLARE c CURSOR STATIC FOR\r\n    SELECT ROUTINE_NAME, ROUTINE_TYPE, DATA_TYPE\r\n    FROM INFORMATION_SCHEMA.ROUTINES\r\n    WHERE ROUTINE_SCHEMA = 'DBO'\r\n\r\nOPEN c\r\nWHILE 1 = 1\r\nBEGIN\r\n    FETCH NEXT FROM c INTO @objname, @objtype, @datatype\r\n    IF @@FETCH_STATUS = -1\r\n        BREAK\r\n    IF @@FETCH_STATUS = 0\r\n    BEGIN\r\n        IF (@objtype = 'PROCEDURE')\r\n            SET @query = 'GRANT {0} ON [dbo].[' + @objname + '] TO [{1}]'\r\n        EXEC sp_executesql @query\r\n    END\r\nEND\r\nCLOSE c\r\nDEALLOCATE c\r\n";

		public static readonly string Format_SetScalarFunctionPermissionsScript_Permissions_RoleName = "\r\n\r\nDECLARE @objname sysname\r\nDECLARE @objtype NVARCHAR(max)\r\nDECLARE @datatype NVARCHAR(max)\r\nDECLARE @query NVARCHAR(max)\r\n\r\nDECLARE @num int\r\nDECLARE c CURSOR STATIC FOR\r\n    SELECT ROUTINE_NAME, ROUTINE_TYPE, DATA_TYPE\r\n    FROM INFORMATION_SCHEMA.ROUTINES\r\n    WHERE ROUTINE_SCHEMA = 'DBO'\r\n\r\nOPEN c\r\nWHILE 1 = 1\r\nBEGIN\r\n    FETCH NEXT FROM c INTO @objname, @objtype, @datatype\r\n    IF @@FETCH_STATUS = -1\r\n        BREAK\r\n    IF @@FETCH_STATUS = 0\r\n    BEGIN\r\n        IF (@objtype = 'FUNCTION' AND @datatype <> 'TABLE')\r\n            SET @query = 'GRANT {0} ON [dbo].[' + @objname + '] TO [{1}]'\r\n        EXEC sp_executesql @query\r\n    END\r\nEND\r\nCLOSE c\r\nDEALLOCATE c\r\n";

		public static readonly string Format_SetInlineTVFPermissionsScript_Permissions_RoleName = "\r\n\r\nDECLARE @objname sysname\r\nDECLARE @objtype NVARCHAR(max)\r\nDECLARE @datatype NVARCHAR(max)\r\nDECLARE @query NVARCHAR(max)\r\n\r\nDECLARE @num int\r\nDECLARE c CURSOR STATIC FOR\r\n    SELECT ROUTINE_NAME, ROUTINE_TYPE, DATA_TYPE\r\n    FROM INFORMATION_SCHEMA.ROUTINES\r\n    WHERE ROUTINE_SCHEMA = 'DBO'\r\n\r\nOPEN c\r\nWHILE 1 = 1\r\nBEGIN\r\n    FETCH NEXT FROM c INTO @objname, @objtype, @datatype\r\n    IF @@FETCH_STATUS = -1\r\n        BREAK\r\n    IF @@FETCH_STATUS = 0\r\n    BEGIN\r\n        -- Grant permissions on inline TVFs\r\n        IF (@objtype = 'FUNCTION' AND @datatype = 'TABLE' AND @objname LIKE 'TVF_%')\r\n            SET @query = 'GRANT {0} ON [dbo].[' + @objname + '] TO [{1}]'\r\n        \r\n        EXEC sp_executesql @query\r\n    END\r\nEND\r\nCLOSE c\r\nDEALLOCATE c";

		public static readonly string Format_SetMultilineTVFPermissionsScript_Permissions_RoleName = "\r\n\r\nDECLARE @objname sysname\r\nDECLARE @objtype NVARCHAR(max)\r\nDECLARE @datatype NVARCHAR(max)\r\nDECLARE @query NVARCHAR(max)\r\n\r\nDECLARE @num int\r\nDECLARE c CURSOR STATIC FOR\r\n    SELECT ROUTINE_NAME, ROUTINE_TYPE, DATA_TYPE\r\n    FROM INFORMATION_SCHEMA.ROUTINES\r\n    WHERE ROUTINE_SCHEMA = 'DBO'\r\n\r\nOPEN c\r\nWHILE 1 = 1\r\nBEGIN\r\n    FETCH NEXT FROM c INTO @objname, @objtype, @datatype\r\n    IF @@FETCH_STATUS = -1\r\n        BREAK\r\n    IF @@FETCH_STATUS = 0\r\n    BEGIN\r\n        -- Grant permissions on inline TVFs\r\n        IF (@objtype = 'FUNCTION' AND @datatype = 'TABLE' AND @objname NOT LIKE 'TVF_%')\r\n            SET @query = 'GRANT {0} ON [dbo].[' + @objname + '] TO [{1}]'\r\n        \r\n        EXEC sp_executesql @query\r\n    END\r\nEND\r\nCLOSE c\r\nDEALLOCATE c";

		public static readonly string Format_SetTablePermissionsScript_Permissions_RoleName = "\r\n\r\nDECLARE @objname sysname\r\nDECLARE @objtype NVARCHAR(max)\r\nDECLARE @datatype NVARCHAR(max)\r\nDECLARE @query NVARCHAR(max)\r\n\r\nDECLARE @num int\r\nDECLARE c CURSOR STATIC FOR\r\n    SELECT TABLE_NAME\r\n    FROM INFORMATION_SCHEMA.TABLES\r\n    WHERE TABLE_SCHEMA = 'DBO'\r\n\r\nOPEN c\r\nWHILE 1 = 1\r\nBEGIN\r\n    FETCH NEXT FROM c INTO @objname\r\n    IF @@FETCH_STATUS = -1\r\n        BREAK\r\n    IF @@FETCH_STATUS = 0\r\n    BEGIN\r\n        SET @query = 'GRANT {0} ON [dbo].[' + @objname + '] TO [{1}]'\r\n        EXEC sp_executesql @query\r\n    END\r\nEND\r\nCLOSE c\r\nDEALLOCATE c";

		public static readonly string Format_SetUDTPermissionsScript_Permissions_RoleName = "\r\n\r\nDECLARE @objname sysname\r\nDECLARE @objtype NVARCHAR(max)\r\nDECLARE @datatype NVARCHAR(max)\r\nDECLARE @query NVARCHAR(max)\r\n\r\nDECLARE @num int\r\nDECLARE c CURSOR STATIC FOR\r\n    SELECT NAME\r\n    FROM sys.types\r\n    WHERE IS_USER_DEFINED = 1\r\n\r\nOPEN c\r\nWHILE 1 = 1\r\nBEGIN\r\n    FETCH NEXT FROM c INTO @objname\r\n    IF @@FETCH_STATUS = -1\r\n        BREAK\r\n    IF @@FETCH_STATUS = 0\r\n    BEGIN\r\n        SET @query = 'GRANT {0} ON TYPE::[dbo].[' + @objname + '] TO [{1}]'\r\n        EXEC sp_executesql @query\r\n    END\r\nEND\r\nCLOSE c\r\nDEALLOCATE c";

		public static readonly string Format_DropAllUsersAndRoleScript_RoleName = "\r\nIF EXISTS\r\n(\r\n    SELECT * FROM sys.database_principals WHERE name = N'{0}' AND type = 'R'\r\n)\r\nBEGIN\r\n    DECLARE @RoleMemberName sysname\r\n\r\n    DECLARE Member_Cursor CURSOR FOR\r\n    SELECT [name]\r\n    FROM sys.database_principals \r\n    WHERE principal_id IN\r\n    (\r\n        SELECT member_principal_id \r\n        FROM sys.database_role_members \r\n        WHERE role_principal_id IN\r\n        (\r\n            SELECT principal_id\r\n            FROM sys.database_principals\r\n            WHERE [name] = N'{0}' AND type = 'R'\r\n        )\r\n    )\r\n\r\n    OPEN Member_Cursor;\r\n    FETCH NEXT FROM Member_Cursor INTO @RoleMemberName\r\n    WHILE @@FETCH_STATUS = 0\r\n    BEGIN\r\n        exec sp_droprolemember @rolename=N'{0}', @membername= @RoleMemberName\r\n\r\n        FETCH NEXT FROM Member_Cursor INTO @RoleMemberName\r\n    END;\r\n\r\n    CLOSE Member_Cursor;\r\n    DEALLOCATE Member_Cursor;\r\nEND\r\n\r\nIF EXISTS\r\n(\r\n    SELECT * FROM sys.database_principals WHERE name = N'{0}' AND type = 'R'\r\n)\r\nDROP ROLE [{0}]\r\n";
	}

	public static readonly int DefaultCommandTimeout;

	private SqlSession sqlSession;

	private int commandTimeout;

	public static void AddSearchRolesToDatabase(SqlSession session)
	{
		Microsoft.Office.Server.Search.Administration.SearchDatabaseRoleManager searchDatabaseRoleManager = new Microsoft.Office.Server.Search.Administration.SearchDatabaseRoleManager(session);
		searchDatabaseRoleManager.ClearRole(RoleNames.SPSearchDBAdmin);
		List<Microsoft.Office.Server.Search.Administration.SQLSecurable> securables = CreateStandardSecurables();
		searchDatabaseRoleManager.AddRole(RoleNames.SPSearchDBAdmin, securables);
	}

	internal static void UpdateSearchRolesForDatabase(SqlSession session)
	{
		Microsoft.Office.Server.Search.Administration.SearchDatabaseRoleManager searchDatabaseRoleManager = new Microsoft.Office.Server.Search.Administration.SearchDatabaseRoleManager(session);
		searchDatabaseRoleManager.EnsureRoleCreated(RoleNames.SPSearchDBAdmin);
		List<Microsoft.Office.Server.Search.Administration.SQLSecurable> list = CreateStandardSecurables();
		foreach (Microsoft.Office.Server.Search.Administration.SQLSecurable item in list)
		{
			searchDatabaseRoleManager.AddPermissionsToRole(RoleNames.SPSearchDBAdmin, item);
		}
	}

	private static List<Microsoft.Office.Server.Search.Administration.SQLSecurable> CreateStandardSecurables()
	{
		List<Microsoft.Office.Server.Search.Administration.SQLSecurable> list = new List<Microsoft.Office.Server.Search.Administration.SQLSecurable>();
		Microsoft.Office.Server.Search.Administration.SQLSecurable item = new Microsoft.Office.Server.Search.Administration.SQLSecurable(Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurableType.StoredProcedure, (Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions)48);
		list.Add(item);
		Microsoft.Office.Server.Search.Administration.SQLSecurable item2 = new Microsoft.Office.Server.Search.Administration.SQLSecurable(Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurableType.ScalarValuedFunction, Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.EXECUTE);
		list.Add(item2);
		Microsoft.Office.Server.Search.Administration.SQLSecurable item3 = new Microsoft.Office.Server.Search.Administration.SQLSecurable(Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurableType.InlineTableValuedFunction, (Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions)5);
		list.Add(item3);
		Microsoft.Office.Server.Search.Administration.SQLSecurable item4 = new Microsoft.Office.Server.Search.Administration.SQLSecurable(Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurableType.MultilineTableValuedFunction, Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.SELECT);
		list.Add(item4);
		Microsoft.Office.Server.Search.Administration.SQLSecurable item5 = new Microsoft.Office.Server.Search.Administration.SQLSecurable(Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurableType.Table, (Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions)47);
		list.Add(item5);
		Microsoft.Office.Server.Search.Administration.SQLSecurable item6 = new Microsoft.Office.Server.Search.Administration.SQLSecurable(Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurableType.UserDefinedType, Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.EXECUTE);
		list.Add(item6);
		return list;
	}

	public SearchDatabaseRoleManager(SqlSession sqlSession)
	{
		this.sqlSession = sqlSession;
		commandTimeout = DefaultCommandTimeout;
	}

	public void AddRole(string roleName, List<Microsoft.Office.Server.Search.Administration.SQLSecurable> securables)
	{
		string s = string.Format(Scripts.Format_AddRoleScript_RoleName, roleName);
		StringReader textReader = new StringReader(s);
		sqlSession.ExecuteScript(textReader, commandTimeout);
		foreach (Microsoft.Office.Server.Search.Administration.SQLSecurable securable in securables)
		{
			AddPermissionsToRole(roleName, securable);
		}
	}

	public void ClearRole(string roleName)
	{
		string sqlScript = string.Format(Scripts.Format_DropAllUsersAndRoleScript_RoleName, roleName);
		RunSqlScript(sqlScript);
	}

	private void EnsureRoleCreated(string roleName)
	{
		string sqlScript = string.Format(CultureInfo.InvariantCulture, "\r\nIF NOT EXISTS (SELECT * FROM sys.database_principals WHERE name = N'{0}' AND type = 'R')\r\n     CREATE ROLE [{0}]\r\n", new object[1] { roleName });
		RunSqlScript(sqlScript);
	}

	private void RunSqlScript(string sqlScript)
	{
		using StringReader textReader = new StringReader(sqlScript);
		sqlSession.ExecuteScript(textReader, commandTimeout);
	}

	private void AddPermissionsToRole(string roleName, Microsoft.Office.Server.Search.Administration.SQLSecurable securable)
	{
		string permissionsAsString = GetPermissionsAsString(securable.Permissions);
		if (!string.IsNullOrEmpty(permissionsAsString))
		{
			string format = string.Empty;
			switch (securable.Type)
			{
			case Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurableType.StoredProcedure:
				format = Scripts.Format_SetSprocPermissionsScript_Permissions_RoleName;
				break;
			case Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurableType.ScalarValuedFunction:
				format = Scripts.Format_SetScalarFunctionPermissionsScript_Permissions_RoleName;
				break;
			case Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurableType.Table:
				format = Scripts.Format_SetTablePermissionsScript_Permissions_RoleName;
				break;
			case Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurableType.InlineTableValuedFunction:
				format = Scripts.Format_SetInlineTVFPermissionsScript_Permissions_RoleName;
				break;
			case Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurableType.MultilineTableValuedFunction:
				format = Scripts.Format_SetMultilineTVFPermissionsScript_Permissions_RoleName;
				break;
			case Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurableType.UserDefinedType:
				format = Scripts.Format_SetUDTPermissionsScript_Permissions_RoleName;
				break;
			}
			string s = string.Format(format, permissionsAsString, roleName);
			StringReader textReader = new StringReader(s);
			sqlSession.ExecuteScript(textReader, commandTimeout);
		}
	}

	private string GetPermissionsAsString(Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions permissions)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if ((permissions & Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.SELECT) != Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.NONE)
		{
			stringBuilder.Append("SELECT");
		}
		if ((permissions & Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.INSERT) != Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.NONE)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(",");
			}
			stringBuilder.Append("INSERT");
		}
		if ((permissions & Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.UPDATE) != Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.NONE)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(",");
			}
			stringBuilder.Append("UPDATE");
		}
		if ((permissions & Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.DELETE) != Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.NONE)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(",");
			}
			stringBuilder.Append("DELETE");
		}
		if ((permissions & Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.EXECUTE) != Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.NONE)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(",");
			}
			stringBuilder.Append("EXECUTE");
		}
		if ((permissions & Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.ALTER) != Microsoft.Office.Server.Search.Administration.SQLSecurable.SecurablePermissions.NONE)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(",");
			}
			stringBuilder.Append("ALTER");
		}
		return stringBuilder.ToString();
	}
}

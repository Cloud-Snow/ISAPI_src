using System.Data.SqlClient;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.119.0")]
internal class SetAutoUpdateAsync : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Enable AUTO_UPDATE_STATISTICS_ASYNC option on the db.";

	public override void Upgrade()
	{
		SqlSession sqlSession = new SqlSession(base.ProfileDatabase.DatabaseConnectionString);
		using (SqlCommand command = new SqlCommand("\r\nIF SERVERPROPERTY('EngineEdition') <> 5\r\nBEGIN\r\n    -- SQL Azure doesnt support turning off statistics\r\n    DECLARE @cmd nvarchar(max)\r\n    SET @cmd = 'ALTER DATABASE [' + DB_NAME() + '] SET AUTO_CREATE_STATISTICS OFF, AUTO_UPDATE_STATISTICS ON, AUTO_UPDATE_STATISTICS_ASYNC ON WITH ROLLBACK IMMEDIATE'\r\n    EXEC (@cmd)\r\nEND\r\n"))
		{
			sqlSession.ExecuteNonQuery(command);
		}
		ExecuteSql("\r\nIF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[proc_UpdateStatistics]') AND type in (N'P', N'PC'))\r\nDROP PROCEDURE [dbo].[proc_UpdateStatistics]\r\nGO\r\n\r\nIF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[proc_UpdateStatisticsInternal]') AND type in (N'P', N'PC'))\r\nDROP PROCEDURE [dbo].[proc_UpdateStatisticsInternal]\r\nGO\r\n");
	}
}

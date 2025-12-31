using System;
using System.Data;
using System.Data.SqlClient;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal sealed class UserProfileADImportOU
{
	[Flags]
	public enum AttributeSyncState
	{
		None = 0,
		SyncFailed = 1,
		InSync = 2,
		SyncError = 4,
		ObjectIDSyncRequired = 8
	}

	private Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping;

	private string ou;

	private bool filterOutUnlicensed;

	private bool needsFullImport;

	private AttributeSyncState attributeSyncStatus;

	internal Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping Mapping => mapping;

	internal string OU => ou;

	internal bool FilterOutUnlicensed => filterOutUnlicensed;

	internal AttributeSyncState AttributeSyncStatus
	{
		get
		{
			return attributeSyncStatus;
		}
		set
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = mapping.UserProfileApplication.GetProfileDatabaseSqlSession(out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_ADImportSetAttributeSyncStatus");
			sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = mapping.DcId;
			sqlCommand.Parameters.Add("@ImportOU", SqlDbType.NVarChar, 1000).Value = OU;
			sqlCommand.Parameters.Add("@AttributeSyncStatus", SqlDbType.SmallInt).Value = value;
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				attributeSyncStatus = value;
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(6379418u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileADImportOU.AttributeSyncStatus: {0}.", ex);
				throw;
			}
		}
	}

	internal bool NeedsFullImport
	{
		get
		{
			return needsFullImport;
		}
		set
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = mapping.UserProfileApplication.GetProfileDatabaseSqlSession(out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_ADImportSetOUFullImport");
			sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = mapping.DcId;
			sqlCommand.Parameters.Add("@ImportOU", SqlDbType.NVarChar, 1000).Value = OU;
			sqlCommand.Parameters.Add("@NeedsFullImport", SqlDbType.Bit).Value = value;
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				needsFullImport = value;
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(3465282u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileADImportOU.NeedsFullImport: {0}.", ex);
				throw;
			}
		}
	}

	internal UserProfileADImportOU(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping, string ou, bool filterOutUnlicensed, bool needsFullImport, AttributeSyncState attributeSyncStatus)
	{
		this.mapping = mapping;
		this.ou = ou;
		this.filterOutUnlicensed = filterOutUnlicensed;
		this.needsFullImport = needsFullImport;
		this.attributeSyncStatus = attributeSyncStatus;
	}
}

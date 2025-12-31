using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration.Claims;

namespace Microsoft.Office.Server.Administration;

internal class MigrateFormsLegacyToFormsClaims
{
	internal static void MigrateFormsLegacyUsersToFormsClaims(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy)
	{
		if (upaProxy == null || upaProxy.Name == null)
		{
			return;
		}
		ULS.SendTraceTag(1731277672u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MigrateFormsLegacyToFormsClaims.Upgrade: Entering for UPA '{0}'", upaProxy.Name);
		long totalMigrated = 0L;
		try
		{
			foreach (Guid partitionID in upaProxy.PartitionIDs)
			{
				long currentRecordId = 0L;
				bool hasRows = true;
				while (hasRows)
				{
					try
					{
						MigrateFormsLegacyUsersToFormsClaims(upaProxy, partitionID, ref currentRecordId, ref hasRows, ref totalMigrated);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1731277673u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MigrateFormsLegacyToFormsClaims.Upgrade: Partition{0}, Exception: {1}", partitionID, ex);
						hasRows = false;
					}
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1731277674u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MigrateFormsLegacyToFormsClaims.Upgrade: Exception: {0}", ex2);
		}
		finally
		{
			ULS.SendTraceTag(1731277675u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MigrateFormsLegacyToFormsClaims.Upgrade: migrated {0} users.", totalMigrated);
		}
	}

	internal static void MigrateFormsLegacyUsersToFormsClaims(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, Guid partitionId, ref long currentRecordId, ref bool hasRows, ref long totalMigrated)
	{
		long num = 1000L;
		List<string> list = new List<string>();
		checked
		{
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				string dbSchema;
				SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "profile_EnumUsers_Full");
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionId;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add(new SqlParameter("@BeginID", currentRecordId));
				sqlCommand.Parameters.Add(new SqlParameter("@EndID", currentRecordId + num));
				currentRecordId += num + 1;
				SqlParameter sqlParameter = sqlCommand.Parameters.Add("@MINID", SqlDbType.BigInt);
				sqlParameter.Direction = ParameterDirection.Output;
				SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@MAXID", SqlDbType.BigInt);
				sqlParameter2.Direction = ParameterDirection.Output;
				hasRows = false;
				using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
				{
					while (sqlDataReader.Read())
					{
						hasRows = true;
						string text = string.Empty;
						try
						{
							text = (string)sqlDataReader["NTName"];
							list.Add(text);
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(1731277676u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MigrateFormsLegacyToFormsClaims.Upgrade: User: {0}, Exception: {1}", text, ex);
						}
					}
				}
				if (sqlParameter.Value == DBNull.Value || sqlParameter2.Value == DBNull.Value)
				{
					hasRows = false;
				}
				else if (sqlParameter.Value != null && sqlParameter2.Value != null)
				{
					if (currentRecordId < (long)sqlParameter.Value)
					{
						currentRecordId = (long)sqlParameter.Value;
					}
					if (currentRecordId > (long)sqlParameter2.Value)
					{
						hasRows = false;
					}
				}
			}
			MigrateFormsLegacyUsersToFormsClaims(partitionId, upaProxy, list, ref totalMigrated);
		}
	}

	internal static void MigrateFormsLegacyUsersToFormsClaims(Guid partitionId, Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, List<string> userSearchList, ref long totalMigrated)
	{
		checked
		{
			try
			{
				foreach (string userSearch in userSearchList)
				{
					int num = -1;
					string text = string.Empty;
					try
					{
						if (SPClaimProviderManager.IsEncodedClaim(userSearch))
						{
							continue;
						}
						num = userSearch.IndexOf('\\');
						if (num < 0)
						{
							num = userSearch.IndexOf(':');
							if (num >= 0)
							{
								string userIdentifier = userSearch.Substring(num + 1);
								string issuerIdentifier = userSearch.Substring(0, num);
								SPClaim claim = SPClaimProviderManager.CreateUserClaim(userIdentifier, SPOriginalIssuerType.Forms, issuerIdentifier);
								text = SPClaimProviderManager.Local.EncodeClaim(claim);
								Microsoft.Office.Server.Administration.AccountMigrationManager.MigrateAccount(partitionId, upaProxy, userSearch, text, null, null);
								ULS.SendTraceTag(1731277677u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MigrateFormsLegacyToFormsClaims.Migrate: User: {0}, Successfully migrated to: {1}", userSearch, text);
								totalMigrated++;
							}
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1731277678u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MigrateFormsLegacyToFormsClaims.Migrate: User: {0}, Failed to migrate to: {1}, Exception: {2}", userSearch, text, ex);
					}
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1731277679u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MigrateFormsLegacyToFormsClaims.Migrate: Exception: {0}", ex2);
			}
		}
	}
}

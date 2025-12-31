using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Text;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.95.0")]
internal class RemoveQueryStringFromPictureUrls : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	private class SqlParam
	{
		internal string PartitionIDParam { get; private set; }

		internal Guid PartitionID { get; private set; }

		internal string RecordIDParam { get; private set; }

		internal long RecordID { get; private set; }

		internal string PictureUrlParam { get; private set; }

		internal string PictureUrl { get; private set; }

		internal SqlParam(string partitionIDParam, string recordIDParam, string pictureUrlParam, Guid partitionID, long recordID, string pictureUrl)
		{
			PartitionIDParam = partitionIDParam;
			RecordIDParam = recordIDParam;
			PictureUrlParam = pictureUrlParam;
			PartitionID = partitionID;
			RecordID = recordID;
			PictureUrl = pictureUrl;
		}

		internal SqlParam(SqlParam param)
		{
			PartitionIDParam = param.PartitionIDParam;
			RecordIDParam = param.RecordIDParam;
			PictureUrlParam = param.PictureUrlParam;
			PartitionID = param.PartitionID;
			RecordID = param.RecordID;
			PictureUrl = param.PictureUrl;
		}
	}

	private class UpdateSql
	{
		internal string Sql { get; private set; }

		internal List<SqlParam> SqlParams { get; private set; }

		internal UpdateSql(string sql, List<SqlParam> sqlParams)
		{
			Sql = sql;
			SqlParams = new List<SqlParam>();
			foreach (SqlParam sqlParam in sqlParams)
			{
				SqlParams.Add(new SqlParam(sqlParam));
			}
		}
	}

	private const int MaxUpdateCommandLimit = 500;

	public override string Description => "Remove the querystring parameters from all profile picture urls.";

	public override void Upgrade()
	{
		try
		{
			StringBuilder stringBuilder = new StringBuilder();
			List<SqlParam> list = new List<SqlParam>();
			List<UpdateSql> list2 = new List<UpdateSql>();
			using (SqlCommand sqlCommand = new SqlCommand("SELECT [PartitionID],[RecordID],[PictureUrl] FROM [dbo].[UserProfile_Full] WHERE [PictureUrl] IS NOT NULL"))
			{
				sqlCommand.CommandType = CommandType.Text;
				using SqlDataReader sqlDataReader = SqlSession.ExecuteReader(sqlCommand);
				string importPhotoListUrl = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetImportPhotoListUrl(ProfileType.User);
				while (sqlDataReader.Read())
				{
					string text = sqlDataReader[2] as string;
					if (!string.IsNullOrEmpty(text) && text.Contains(importPhotoListUrl) && Uri.TryCreate(text, UriKind.RelativeOrAbsolute, out var result) && result != null && result.Query != null)
					{
						string leftPart = result.GetLeftPart(UriPartial.Path);
						Guid guid = sqlDataReader.GetGuid(0);
						long @int = sqlDataReader.GetInt64(1);
						stringBuilder.AppendLine(GetRowUpdate(leftPart, guid, @int, list));
						if (list.Count >= 500)
						{
							UpdateSql item = new UpdateSql(stringBuilder.ToString(), list);
							list2.Add(item);
							stringBuilder.Clear();
							list.Clear();
						}
					}
				}
				if (list.Count > 0)
				{
					UpdateSql item2 = new UpdateSql(stringBuilder.ToString(), list);
					list2.Add(item2);
				}
			}
			foreach (UpdateSql item3 in list2)
			{
				ExecuteUpgradeQuery(item3.Sql, item3.SqlParams);
			}
		}
		catch (Exception ex)
		{
			base.Log.DebugTag(2883593u, "Microsoft.Office.Server.Upgrade.RemoveQueryStringFromPictureUrls.Upgrade:Exception:{0}.", ex.ToString());
			throw;
		}
	}

	private void ExecuteUpgradeQuery(string upgradeQuery, List<SqlParam> updateParams)
	{
		using (SqlCommand sqlCommand = new SqlCommand(upgradeQuery))
		{
			sqlCommand.CommandType = CommandType.Text;
			foreach (SqlParam updateParam in updateParams)
			{
				SqlParameter sqlParameter = new SqlParameter(updateParam.PartitionIDParam, updateParam.PartitionID);
				sqlParameter.SqlDbType = SqlDbType.UniqueIdentifier;
				sqlCommand.Parameters.Add(sqlParameter);
				SqlParameter sqlParameter2 = new SqlParameter(updateParam.RecordIDParam, updateParam.RecordID);
				sqlParameter2.SqlDbType = SqlDbType.BigInt;
				sqlCommand.Parameters.Add(sqlParameter2);
				SqlParameter sqlParameter3 = new SqlParameter(updateParam.PictureUrlParam, updateParam.PictureUrl);
				sqlParameter3.SqlDbType = SqlDbType.NVarChar;
				sqlCommand.Parameters.Add(sqlParameter3);
			}
			SqlSession.ExecuteNonQuery(sqlCommand);
		}
		base.Log.DebugTag(2883594u, "Microsoft.Office.Server.Upgrade.RemoveQueryStringFromPictureUrls.ExecuteUpgradeQuery: Update count={0}.", updateParams.Count);
	}

	private static string GetRowUpdate(string pictureUrl, Guid partitionId, long recordId, List<SqlParam> updateParams)
	{
		string text = updateParams.Count.ToString(CultureInfo.InvariantCulture);
		string text2 = "@PixUrl" + text;
		string text3 = "@PartID" + text;
		string text4 = "@RecID" + text;
		StringBuilder stringBuilder = new StringBuilder("UPDATE [dbo].[UserProfile_Full] SET PictureUrl=" + text2 + " WHERE PartitionID=" + text3 + " AND RecordID=" + text4 + ";");
		SqlParam item = new SqlParam(text3, text4, text2, partitionId, recordId, pictureUrl);
		updateParams.Add(item);
		return stringBuilder.ToString();
	}
}

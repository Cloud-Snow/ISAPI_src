using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.53.0")]
internal class UpdateTenantDefaultUPAPermissions : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Updates the SerializedUserAcl field for each tenant to make sure the new social features are enabled by default, but only if the use of old social features is permitted.";

	public override void Upgrade()
	{
		StringBuilder stringBuilder = new StringBuilder();
		using (SqlCommand sqlCommand = new SqlCommand("SELECT [PartitionID],[SerializedUserAcl] from [dbo].[Tenants]"))
		{
			sqlCommand.CommandType = CommandType.Text;
			using SqlDataReader sqlDataReader = SqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				Guid guid = sqlDataReader.GetGuid(0);
				if (!(sqlDataReader[1] is string { Length: not 0 } text))
				{
					continue;
				}
				SPAclFormatter sPAclFormatter = new SPAclFormatter();
				SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> sPAcl;
				try
				{
					sPAcl = sPAclFormatter.Deserialize<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights>(text);
				}
				catch (XmlException ex)
				{
					base.Log.DebugTag(2467712u, "User ACL incorrectly serialized for partition {0}.\n{1}", guid, ex.ToString());
					continue;
				}
				if (sPAcl.Count == 0)
				{
					continue;
				}
				bool flag = false;
				foreach (SPAce<Microsoft.Office.Server.Administration.UserProfileApplicationUserRights> item in sPAcl)
				{
					if (Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseSocialFeatures == (item.GrantRightsMask & Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseSocialFeatures))
					{
						item.GrantRightsMask |= Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseMicrobloggingAndFollowing;
						flag = true;
					}
				}
				if (flag)
				{
					SPAclFormatter sPAclFormatter2 = new SPAclFormatter();
					string serializedAcl = sPAclFormatter2.Serialize(sPAcl);
					stringBuilder.AppendLine(GetRowUpdate(serializedAcl, guid));
				}
			}
		}
		if (stringBuilder.Length > 0)
		{
			ExecuteUpgradeQuery(stringBuilder.ToString());
		}
	}

	private void ExecuteUpgradeQuery(string upgradeQuery)
	{
		using SqlCommand sqlCommand = new SqlCommand(upgradeQuery);
		sqlCommand.CommandType = CommandType.Text;
		SqlSession.ExecuteNonQuery(sqlCommand);
	}

	private static string GetRowUpdate(string serializedAcl, Guid partitionId)
	{
		StringBuilder stringBuilder = new StringBuilder("UPDATE [dbo].[Tenants] SET SerializedUserAcl='");
		stringBuilder.Append(serializedAcl);
		stringBuilder.Append("' WHERE PartitionID='");
		stringBuilder.Append(partitionId);
		stringBuilder.Append("';");
		return stringBuilder.ToString();
	}
}

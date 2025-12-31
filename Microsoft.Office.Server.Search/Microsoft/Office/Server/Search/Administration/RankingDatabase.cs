using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using Microsoft.Ceres.SearchCore.Admin.Config;
using Microsoft.Ceres.SearchCore.Admin.Model;
using Microsoft.Office.Server.Data;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class RankingDatabase : Microsoft.Office.Server.Search.Administration.IRankingDatabase
{
	private SearchServiceApplication searchApplication;

	private SqlSession sqlSession;

	private SqlSession Sql
	{
		get
		{
			if (sqlSession == null)
			{
				sqlSession = new SqlSession(searchApplication.SearchSettingsDatabaseConnectionString);
			}
			return sqlSession;
		}
	}

	internal RankingDatabase(SearchServiceApplication searchApplication)
	{
		this.searchApplication = searchApplication;
	}

	public List<RankingModel> GetRankingModels(Ranking manager, RankingFilter rankingFilter)
	{
		List<RankingModel> list = new List<RankingModel>();
		SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetRankingModelsOM");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPSiteSubscriptionId;
		sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPSiteId;
		sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPWebId;
		sqlCommand.Parameters.Add("@FarmId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPFarmId;
		sqlCommand.Parameters.Add("@RankingModelFilter", SqlDbType.Int).Value = (int)rankingFilter;
		SqlDataReader sqlDataReader = Sql.ExecuteReader(sqlCommand);
		using (sqlDataReader)
		{
			while (sqlDataReader.Read())
			{
				RankingModel item = CreateRankingModelFromRow(manager, sqlDataReader);
				list.Add(item);
			}
			return list;
		}
	}

	public IEnumerable<IRankingModel> GetAllRankingModelsForCeres()
	{
		List<Microsoft.Ceres.SearchCore.Admin.Model.RankingModel> list = new List<Microsoft.Ceres.SearchCore.Admin.Model.RankingModel>();
		SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetRankingModels");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlDataReader sqlDataReader = Sql.ExecuteReader(sqlCommand);
		using (sqlDataReader)
		{
			while (sqlDataReader.Read())
			{
				Microsoft.Ceres.SearchCore.Admin.Model.RankingModel item = CreateCeresRankingModelFromRow(sqlDataReader);
				list.Add(item);
			}
			return list;
		}
	}

	public void AddRankingModel(Ranking manager, RankingModel model, int maxRankingModelsPerTenant)
	{
		if (model.IsDefault)
		{
			throw new Exception("Can't create a default model. Please create a generic model and then make it default");
		}
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_AddRankingModelOM"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int);
			sqlCommand.Parameters["@ReturnValue"].Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPSiteSubscriptionId;
			sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPSiteId;
			sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPWebId;
			sqlCommand.Parameters.Add("@FarmId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPFarmId;
			sqlCommand.Parameters.Add("@SourceId", SqlDbType.UniqueIdentifier).Value = model.ResultSourceId;
			sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = model.ID;
			sqlCommand.Parameters.Add("@InternalModelId", SqlDbType.UniqueIdentifier).Value = model.InternalId;
			sqlCommand.Parameters.Add("@ModelXml", SqlDbType.NVarChar).Value = model.InternalModelXml;
			sqlCommand.Parameters.Add("@ModelName", SqlDbType.NVarChar).Value = model.Name;
			sqlCommand.Parameters.Add("@ModelDescription", SqlDbType.NVarChar).Value = model.Description;
			sqlCommand.Parameters.Add("@MaxRankingModelsPerTenant", SqlDbType.Int).Value = maxRankingModelsPerTenant;
			try
			{
				Sql.ExecuteNonQuery(sqlCommand);
			}
			catch (SqlException ex)
			{
				if (2627 == ex.Number)
				{
					throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DuplicateIdException_FormatMessage), new object[2]
					{
						Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RankingModel_Name),
						model.ID
					}));
				}
				throw;
			}
			int num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
			switch (num)
			{
			case -1:
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RankingModel_NumberOfRankingModelsExceeded_Message), new object[1] { maxRankingModelsPerTenant }));
			default:
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_RankingModelCantCreate_Error), new object[1] { num.ToString() }));
			case 0:
				break;
			}
		}
		new Schema(searchApplication).ForceIndexConfigUpdateInternal();
	}

	public void RemoveRankingModel(Ranking manager, RankingModel model)
	{
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteRankingModelOM"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int);
			sqlCommand.Parameters["@ReturnValue"].Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPSiteSubscriptionId;
			sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPSiteId;
			sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPWebId;
			sqlCommand.Parameters.Add("@FarmId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPFarmId;
			sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = model.ID;
			sqlCommand.Parameters.Add("@InternalModelId", SqlDbType.UniqueIdentifier).Value = model.InternalId;
			Sql.ExecuteNonQuery(sqlCommand);
			if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 1)
			{
				throw new DeletedConcurrencyException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
				{
					Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RankingModel_Name),
					model.ID
				}));
			}
		}
		new Schema(searchApplication).ForceIndexConfigUpdateInternal();
	}

	public void UpdateRankingModel(Ranking manager, RankingModel model)
	{
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateRankingModelOM"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int);
			sqlCommand.Parameters["@ReturnValue"].Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPSiteSubscriptionId;
			sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPSiteId;
			sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPWebId;
			sqlCommand.Parameters.Add("@FarmId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPFarmId;
			sqlCommand.Parameters.Add("@SourceId", SqlDbType.UniqueIdentifier).Value = model.ResultSourceId;
			sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = model.ID;
			sqlCommand.Parameters.Add("@InternalModelId", SqlDbType.UniqueIdentifier).Value = model.InternalId;
			sqlCommand.Parameters.Add("@ModelXml", SqlDbType.NVarChar).Value = model.InternalModelXml;
			sqlCommand.Parameters.Add("@ModelName", SqlDbType.NVarChar).Value = model.Name;
			sqlCommand.Parameters.Add("@ModelDescription", SqlDbType.NVarChar).Value = model.Description;
			Sql.ExecuteNonQuery(sqlCommand);
			if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 1)
			{
				throw new DeletedConcurrencyException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
				{
					Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RankingModel_Name),
					model.ID
				}));
			}
		}
		new Schema(searchApplication).ForceIndexConfigUpdateInternal();
	}

	public void SetDefaultRankingModel(Ranking manager, RankingModel model)
	{
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SetDefaultRankingModelOM"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int);
			sqlCommand.Parameters["@ReturnValue"].Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPSiteSubscriptionId;
			sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPSiteId;
			sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPWebId;
			sqlCommand.Parameters.Add("@FarmId", SqlDbType.UniqueIdentifier).Value = manager.Owner.SPFarmId;
			sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = model.ID;
			sqlCommand.Parameters.Add("@InternalModelId", SqlDbType.UniqueIdentifier).Value = model.InternalId;
			Sql.ExecuteNonQuery(sqlCommand);
			if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 1)
			{
				throw new DeletedConcurrencyException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
				{
					Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RankingModel_Name),
					model.ID
				}));
			}
		}
		new Schema(searchApplication).ForceIndexConfigUpdateInternal();
	}

	public void RemoveRelevanceSettingsForTenant(Guid tenantId)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_RemoveRelevanceSettingsForTenant");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = tenantId;
		Sql.ExecuteNonQuery(sqlCommand);
	}

	private static RankingModel CreateRankingModelFromRow(Ranking ranking, SqlDataReader reader)
	{
		return new RankingModel(ranking, (Guid)reader["ModelId"], (Guid)reader["InternalModelId"], (bool)reader["IsDefault"], (bool)reader["IsBuiltIn"], (string)reader["ModelXml"], (DateTime)reader["LastModified"], (Guid)reader["SourceId"], (string)reader["ModelName"], (string)reader["ModelDescription"]);
	}

	private static Microsoft.Ceres.SearchCore.Admin.Model.RankingModel CreateCeresRankingModelFromRow(SqlDataReader reader)
	{
		return new Microsoft.Ceres.SearchCore.Admin.Model.RankingModel((Guid)reader["TenantId"], (Guid)reader["ModelId"], "RankingModel", (string)reader["ModelXml"], (bool)reader["IsDefault"]);
	}
}

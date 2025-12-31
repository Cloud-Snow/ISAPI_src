using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using Microsoft.Office.Server.Data;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class LanguageResourcesDatabase
{
	private SearchServiceApplication _searchApplication;

	private SqlSession Sql
	{
		get
		{
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo() && _searchApplication.UseSearchSettingDbForLanguageResources)
			{
				return _searchApplication.SearchSettingsStoreSqlSession;
			}
			return _searchApplication.SearchAdminDatabase.SqlSession;
		}
	}

	internal LanguageResourcesDatabase(SearchServiceApplication searchApplication)
	{
		_searchApplication = searchApplication;
	}

	internal List<LanguageResourcePhrase> GetLanguagePhrases(Ranking ranking, LanguageResourceType type, CultureInfo culture, RankingFilter rankingFilter)
	{
		SqlCommand sqlCommand = new SqlCommand((rankingFilter != RankingFilter.Administration) ? "dbo.proc_MSS_GetAllLanguagePhrases" : "dbo.proc_MSS_GetLanguagePhrases");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		if (rankingFilter == RankingFilter.Administration)
		{
			sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = ranking.Owner.SPSiteSubscriptionId;
			sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = ranking.Owner.SPSiteId;
			sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = ranking.Owner.SPWebId;
		}
		sqlCommand.Parameters.Add("@Type", SqlDbType.Int).Value = type;
		sqlCommand.Parameters.Add("@Locale", SqlDbType.Int).Value = culture.LCID;
		SqlDataReader sqlDataReader = Sql.ExecuteReader(sqlCommand);
		List<LanguageResourcePhrase> list = new List<LanguageResourcePhrase>();
		using (sqlDataReader)
		{
			while (sqlDataReader.Read())
			{
				LanguageResourcePhrase languageResourcePhrase = CreateLanguageResourcePhraseFromRow(ranking, sqlDataReader);
				if (languageResourcePhrase != null)
				{
					list.Add(languageResourcePhrase);
				}
			}
			return list;
		}
	}

	internal List<int> GetLanguageResources(Ranking ranking)
	{
		SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetLanguageResources");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlDataReader sqlDataReader = Sql.ExecuteReader(sqlCommand);
		List<int> list = new List<int>();
		using (sqlDataReader)
		{
			while (sqlDataReader.Read())
			{
				list.Add((int)sqlDataReader["Locale"]);
			}
			return list;
		}
	}

	internal void AddLanguageResourcePhrase(LanguageResourcePhrase languageResourcePhrase)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_AddLanguageResource");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@Locale", SqlDbType.Int).Value = languageResourcePhrase.Culture.LCID;
		sqlCommand.Parameters.Add("@Type", SqlDbType.Int).Value = languageResourcePhrase.Type;
		sqlCommand.Parameters.Add("@Phrase", SqlDbType.NVarChar).Value = languageResourcePhrase.Phrase;
		sqlCommand.Parameters.Add("@Mapping", SqlDbType.NVarChar).Value = languageResourcePhrase.Mapping;
		sqlCommand.Parameters.Add("@Author", SqlDbType.NVarChar).Value = languageResourcePhrase.Author;
		sqlCommand.Parameters.Add("@Created", SqlDbType.DateTime).Value = languageResourcePhrase.Created;
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = languageResourcePhrase.Key.TenantId;
		sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = languageResourcePhrase.Key.SiteId;
		sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = languageResourcePhrase.Key.WebId;
		sqlCommand.Parameters.Add("@SourceId", SqlDbType.UniqueIdentifier).Value = languageResourcePhrase.Key.SourceId;
		try
		{
			Sql.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			if (2627 == ex.Number)
			{
				throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LanguageResources_DuplicateError));
			}
			throw;
		}
	}

	internal void RemoveLanguageResourcePhrase(LanguageResourcePhrase languageResourcePhrase)
	{
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteLanguageResource");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int);
		sqlCommand.Parameters["@ReturnValue"].Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@Locale", SqlDbType.Int).Value = languageResourcePhrase.Culture.LCID;
		sqlCommand.Parameters.Add("@Type", SqlDbType.Int).Value = languageResourcePhrase.Type;
		sqlCommand.Parameters.Add("@Phrase", SqlDbType.NVarChar).Value = languageResourcePhrase.Phrase;
		sqlCommand.Parameters.Add("@Mapping", SqlDbType.NVarChar).Value = languageResourcePhrase.Mapping;
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = languageResourcePhrase.Key.TenantId;
		sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = languageResourcePhrase.Key.SiteId;
		sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = languageResourcePhrase.Key.WebId;
		sqlCommand.Parameters.Add("@SourceId", SqlDbType.UniqueIdentifier).Value = languageResourcePhrase.Key.SourceId;
		Sql.ExecuteNonQuery(sqlCommand);
		if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 1)
		{
			throw new DeletedConcurrencyException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LanguageResources_NotFoundError));
		}
	}

	private static LanguageResourcePhrase CreateLanguageResourcePhraseFromRow(Ranking ranking, SqlDataReader reader)
	{
		LanguageResourceType type = (LanguageResourceType)(short)reader["Type"];
		string mapping = null;
		if (reader["Mapping"] != DBNull.Value)
		{
			mapping = (string)reader["Mapping"];
		}
		return new LanguageResourcePhrase(ranking, type, (int)reader["Locale"], (string)reader["Phrase"], (Guid)reader["TenantId"], (Guid)reader["SiteId"], (Guid)reader["WebId"], (Guid)reader["sourceId"], mapping, (string)reader["Author"], (DateTime)reader["Created"]);
	}
}

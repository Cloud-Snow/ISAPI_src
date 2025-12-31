using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.Globalization;
using System.Security.Permissions;
using System.Text.RegularExpressions;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class QueryLogUtility
{
	internal static short GetPartitionBucket(Microsoft.Office.Server.Search.Administration.CrcComputation crc, string UserQuery, int LCID = 1033)
	{
		int hash = GetHash(crc, UserQuery, LCID);
		return GetPartitionBucket(hash);
	}

	internal static int GetHash(Microsoft.Office.Server.Search.Administration.CrcComputation crc, string text, int LCID = 1033)
	{
		if (string.IsNullOrEmpty(text))
		{
			return 0;
		}
		CultureInfo culture = new CultureInfo(LCID);
		text = text.ToLower(culture);
		text = Regex.Replace(text, "\\s", "");
		uint num = crc.Crc32(text);
		return (int)(num & 0x7FFFFFFF);
	}

	internal static short GetPartitionBucket(int hash)
	{
		return (short)(hash % 4096);
	}

	internal static int GetDocId(SearchServiceApplication ssa, string url)
	{
		Microsoft.Office.Server.Search.Administration.CrcComputation crc = Microsoft.Office.Server.Search.Query.QueryLogger.GetPageImpressionQueue(ssa).QueryLogCRCComputation();
		int hash = GetHash(crc, url);
		short partitionBucket = GetPartitionBucket(hash);
		QueryLogSettings queryLogSettings = new QueryLogSettings(ssa);
		Guid partition = queryLogSettings.GetPartition(partitionBucket);
		LinksStore linksStore = ssa.LinksStores[partition];
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_QLog_GetDocId"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar).Value = url;
			sqlCommand.Parameters.Add("@urlHash", SqlDbType.Int).Value = hash;
			using SqlDataReader sqlDataReader = linksStore.Database.SqlSession.ExecuteReader(sqlCommand);
			int num = 0;
			while (sqlDataReader.Read())
			{
				object obj = sqlDataReader[0];
				if (obj != DBNull.Value)
				{
					return (int)obj;
				}
				num++;
			}
		}
		return -1;
	}

	internal static long AllocatePageImpressionIds(SearchServiceApplication searchApp, long poolSize)
	{
		if (poolSize > 0)
		{
			SqlSession searchSettingsStoreSqlSession = searchApp.SearchSettingsStoreSqlSession;
			using SqlCommand sqlCommand = new SqlCommand("proc_MSS_QLog_AllocatePageImpressionIds");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add(new SqlParameter("@numIds", poolSize));
			using SqlDataReader sqlDataReader = searchSettingsStoreSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.Read())
			{
				return (long)sqlDataReader[0];
			}
			throw new InvalidOperationException("QueryLogUtility: Failed to allocate page impression Ids. NextId wasn't returned.");
		}
		return -1L;
	}

	internal static bool IsQLogPartitionInUse(SearchServiceApplication searchApp, Guid linksStoreId)
	{
		ULS.SendTraceTag(2140161u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "QueryLogUtility::IsQLogPartitionInUse linkStoreId {0}", linksStoreId);
		SqlSession sqlSession = searchApp.SearchAdminDatabase.SqlSession;
		using (SqlCommand sqlCommand = new SqlCommand("proc_MSS_QLog_IsPartitionInUse"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@linksStoreId", SqlDbType.UniqueIdentifier).Value = linksStoreId;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlSession.ExecuteNonQuery(sqlCommand);
			if ((int)sqlCommand.Parameters["@ReturnValue"].Value != 0)
			{
				return true;
			}
		}
		return false;
	}

	internal static string[] GetTopQueryStringsForUrlInternal(SearchServiceApplication ssa, string url, int topCount)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(url, "url", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, 1024);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(topCount, "topCount", 0, int.MaxValue);
		int num = -1;
		try
		{
			num = GetDocId(ssa, url);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1980183u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Getting document identifier for url {0} failed with error {1}", url, ex);
			throw;
		}
		string[] array = new string[topCount];
		if (num >= 0)
		{
			List<IAsyncResult> list = new List<IAsyncResult>();
			try
			{
				foreach (LinksStore item2 in (IEnumerable<LinksStore>)ssa.LinksStores)
				{
					Microsoft.Office.Server.Search.Administration.AsyncSqlSession asyncSqlSession = new Microsoft.Office.Server.Search.Administration.AsyncSqlSession(item2.Database.SqlSession);
					using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_QLog_GetTopQueryStringsForUrl");
					sqlCommand.CommandType = CommandType.StoredProcedure;
					sqlCommand.Parameters.Add("@docId", SqlDbType.Int).Value = num;
					sqlCommand.Parameters.Add("@topCount", SqlDbType.Int).Value = topCount;
					IAsyncResult item = asyncSqlSession.BeginExecuteReader(null, null, sqlCommand, CommandBehavior.Default);
					list.Add(item);
				}
			}
			catch (SqlException ex2)
			{
				Microsoft.Office.Server.Search.Administration.AsyncSqlSession.WaitAllAsyncResults(list);
				ULS.SendTraceTag(1980184u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "GetTopQueryStringsForUrlInternal: Error while getting url clicks statistics {0}", ex2.ToString());
				throw;
			}
			catch (InvalidOperationException ex3)
			{
				Microsoft.Office.Server.Search.Administration.AsyncSqlSession.WaitAllAsyncResults(list);
				ULS.SendTraceTag(1980185u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "GetTopQueryStringsForUrlInternal: Error while getting url clicks statistics {0}", ex3.ToString());
				throw;
			}
			finally
			{
				if (list != null && list.Count > 0)
				{
					using DataTable dataTable = new DataTable();
					dataTable.Locale = CultureInfo.InvariantCulture;
					Microsoft.Office.Server.Search.Administration.AsyncSqlSession.WaitAllAsyncResults(list);
					foreach (IAsyncResult item3 in list)
					{
						Microsoft.Office.Server.Search.Administration.AsyncReaderRequest asyncReaderRequest = item3 as Microsoft.Office.Server.Search.Administration.AsyncReaderRequest;
						if (asyncReaderRequest != null)
						{
							using Microsoft.Office.Server.Search.Administration.DataReaderAdapter dataReaderAdapter = new Microsoft.Office.Server.Search.Administration.DataReaderAdapter();
							using SqlDataReader dataReader = Microsoft.Office.Server.Search.Administration.AsyncSqlSession.EndExecuteReader(asyncReaderRequest);
							using DataTable dataTable2 = new DataTable();
							dataTable2.Locale = CultureInfo.InvariantCulture;
							dataReaderAdapter.FillFromReader(dataTable2, dataReader);
							dataTable.Merge(dataTable2);
						}
						asyncReaderRequest.Connection.Close();
					}
					DataRow[] array2 = dataTable.Select("", "frequency DESC");
					for (int i = 0; i < topCount && i < array2.Length; i++)
					{
						array[i] = array2[i][0] as string;
					}
				}
			}
		}
		return array;
	}

	internal static int[] GetClickFrequenciesForUrlInternal(SearchServiceApplication ssa, string url, DateTime referenceDate)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(url, "url", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, 1024);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(referenceDate, "referenceDate", SqlDateTime.MinValue.Value, SqlDateTime.MaxValue.Value);
		int[] array = new int[2];
		int[] array2 = array;
		int num = -1;
		try
		{
			num = GetDocId(ssa, url);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1980186u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Getting document identifier for url {0} failed with error {1}", url, ex);
			throw;
		}
		if (num >= 0)
		{
			List<IAsyncResult> list = new List<IAsyncResult>();
			try
			{
				foreach (LinksStore item2 in (IEnumerable<LinksStore>)ssa.LinksStores)
				{
					Microsoft.Office.Server.Search.Administration.AsyncSqlSession asyncSqlSession = new Microsoft.Office.Server.Search.Administration.AsyncSqlSession(item2.Database.SqlSession);
					using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_QLog_GetClickFrequenciesForUrl");
					sqlCommand.CommandType = CommandType.StoredProcedure;
					sqlCommand.Parameters.Add("@docId", SqlDbType.Int).Value = num;
					sqlCommand.Parameters.Add("@referenceDate", SqlDbType.DateTime).Value = referenceDate;
					IAsyncResult item = asyncSqlSession.BeginExecuteReader(null, null, sqlCommand, CommandBehavior.Default);
					list.Add(item);
				}
			}
			catch (SqlException ex2)
			{
				Microsoft.Office.Server.Search.Administration.AsyncSqlSession.WaitAllAsyncResults(list);
				ULS.SendTraceTag(1980187u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "GetClickFrequenciesForUrlInternal: Error while getting url clicks statistics {0}", ex2.ToString());
				throw;
			}
			catch (InvalidOperationException ex3)
			{
				Microsoft.Office.Server.Search.Administration.AsyncSqlSession.WaitAllAsyncResults(list);
				ULS.SendTraceTag(1980188u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "GetClickFrequenciesForUrlInternal: Error while getting url clicks statistics {0}", ex3.ToString());
				throw;
			}
			finally
			{
				if (list != null && list.Count > 0)
				{
					Microsoft.Office.Server.Search.Administration.AsyncSqlSession.WaitAllAsyncResults(list);
					foreach (IAsyncResult item3 in list)
					{
						Microsoft.Office.Server.Search.Administration.AsyncReaderRequest asyncReaderRequest = item3 as Microsoft.Office.Server.Search.Administration.AsyncReaderRequest;
						if (asyncReaderRequest != null)
						{
							using (new Microsoft.Office.Server.Search.Administration.DataReaderAdapter())
							{
								using SqlDataReader sqlDataReader = Microsoft.Office.Server.Search.Administration.AsyncSqlSession.EndExecuteReader(asyncReaderRequest);
								int num2 = 0;
								while (sqlDataReader.Read())
								{
									object obj = sqlDataReader[0];
									if (DBNull.Value != obj)
									{
										int num3 = (int)obj;
										ULS.SendTraceTag(1980189u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Found valid entry {0} for url {1}", num3, url);
										array2[num2] += num3;
									}
									else
									{
										ULS.SendTraceTag(1980190u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Found a DBNull entry for url {0}", url);
										ref int reference = ref array2[num2];
										reference = reference;
									}
									num2++;
								}
							}
						}
						asyncReaderRequest.Connection.Close();
					}
				}
			}
		}
		return array2;
	}
}

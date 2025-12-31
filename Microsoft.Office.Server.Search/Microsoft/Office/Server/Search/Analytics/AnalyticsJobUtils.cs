using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.SearchCore.Admin.Config;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

internal class AnalyticsJobUtils
{
	internal const string TenantRefeedList = "TenantRefeedList";

	internal const string ProcessImportTables = "ProcessImportTables";

	private const int MaxTenantIdsToLogPerMessage = 10;

	private const string sqlexistscript = "\r\nSELECT COUNT(name) FROM dbo.sysobjects WHERE name LIKE '{0}_Processing'";

	private const string sqlrenamescript = "\r\nDECLARE @numrows INT\r\nDECLARE @idx INT\r\nDECLARE @oldname SYSNAME\r\nDECLARE @renamedname SYSNAME\r\n\r\nDECLARE @renamelist TABLE (\r\n  Id INT NOT NULL PRIMARY KEY IDENTITY(1,1),\r\n  originaltablename SYSNAME NOT NULL,\r\n  newtablename SYSNAME  NOT NULL\r\n);\r\n\r\nINSERT INTO @renamelist(originaltablename, newtablename)\r\nSELECT name, name + '_Processing' FROM dbo.sysobjects WHERE name LIKE '{0}'\r\n\r\nSET @numrows=@@ROWCOUNT\r\nSET @idx=0\r\nWHILE @idx<@numrows\r\n  BEGIN\r\n    SET @idx = @idx + 1\r\n    SELECT @oldname=originaltablename, @renamedname=newtablename FROM @renamelist WHERE Id=@idx\r\n    EXEC ('sp_rename @objname = N''dbo.' + @oldname + ''', @newname = N''' + @renamedname + '''')\r\n  END";

	private const string sqldeletescript = "\r\nDECLARE @numrows INT\r\nDECLARE @idx INT\r\nDECLARE @deletetablename SYSNAME\r\n\r\nDECLARE @deletelist TABLE (\r\n  Id INT NOT NULL PRIMARY KEY IDENTITY(1,1),\r\n  tablename SYSNAME NOT NULL\r\n);\r\n\r\nINSERT INTO @deletelist(tablename)\r\nSELECT name FROM dbo.sysobjects WHERE name LIKE '{0}_Processing'\r\n\r\nSET @numrows=@@ROWCOUNT\r\nSET @idx=0\r\nWHILE @idx<@numrows\r\n  BEGIN\r\n    SET @idx = @idx + 1\r\n    SELECT @deletetablename=tablename FROM @deletelist WHERE Id=@idx\r\n    EXEC ('DROP TABLE dbo.' + @deletetablename)\r\n  END";

	private static readonly Dictionary<string, List<string>> AnalysisUpdateGroupsMap = new Dictionary<string, List<string>>
	{
		{
			"SearchAnalytics",
			new List<string> { "Link analysis", "People analysis" }
		},
		{
			"UsageAnalytics",
			new List<string> { "Usage analysis" }
		},
		{
			"GraphIndexFeeder",
			new List<string> { "Graph index analysis" }
		},
		{
			"ExternalContent",
			new List<string> { "External content analysis" }
		},
		{
			"BuzzCounts",
			new List<string> { "Buzz analysis" }
		}
	};

	private static readonly Dictionary<string, List<string>> AnalysisImportTableMap = new Dictionary<string, List<string>>
	{
		{
			"BuzzCounts",
			new List<string> { "MSSBuzzCounts_TenantMoveTemp_%_Imported" }
		},
		{
			"Tags",
			new List<string> { "MSSTags_TenantMoveTemp_%_Imported" }
		},
		{
			"SignalStoreInput",
			new List<string> { "MSSFollows_TenantMoveTemp_%_Imported" }
		},
		{
			"UsageAnalytics",
			new List<string> { "RecsItemData_TenantMoveTemp_%_Imported", "AnalyticsItemData_TenantMoveTemp_%_Imported" }
		}
	};

	internal static IAnalysisEngineAgent GetAnalysisEngine(SystemClient systemClient, string eventPrefix, string jobDisplayName)
	{
		IAnalysisEngineAgent managementAgentClient = systemClient.GetManagementAgentClient<IAnalysisEngineAgent>(systemClient.NodeName, "AnalysisEngineComponent");
		if (managementAgentClient == null)
		{
			ULS.SendMappedEventTag(2122965u, ULSEvent.eventSearch_AnalyticsUnableToConnectToAnalysisEngine, eventPrefix, jobDisplayName);
			throw new ServiceNotFoundException("Could not find AnalysisEngine Service. This typically happens during startup when the timerjob is started before SSA is started or even provisioned.");
		}
		return managementAgentClient;
	}

	internal static SearchServiceApplication GetSearchServiceApplication(SPFarm farm, Guid ssaId, string eventPrefix, string jobDisplayName)
	{
		SearchServiceApplication searchServiceApplication = farm.GetObject(ssaId) as SearchServiceApplication;
		if (searchServiceApplication == null)
		{
			ULS.SendMappedEventTag(2122966u, ULSEvent.eventSearch_AnalyticsUnableToResolveSSA, eventPrefix, jobDisplayName);
			throw new ServiceNotFoundException("Failed to locate Search Service Application");
		}
		return searchServiceApplication;
	}

	internal static string GetDateTimeStringFromNullableDateTime(DateTime? nullableDate, bool assumeUtc = false)
	{
		if (nullableDate.HasValue)
		{
			DateTime value = nullableDate.Value;
			DateTimeKind kind = value.Kind;
			DateTime value2 = ((!(kind != DateTimeKind.Utc && !assumeUtc)) ? value : value.ToUniversalTime());
			return DateTime.SpecifyKind(value2, DateTimeKind.Utc).ToString(CultureInfo.InvariantCulture);
		}
		return string.Empty;
	}

	private static IEnumerable<IndexedUpdateGroup> GetAnalysisUpdateGroups(string analysisName)
	{
		if (!AnalysisUpdateGroupsMap.ContainsKey(analysisName))
		{
			return new List<IndexedUpdateGroup>();
		}
		List<string> analysisUpdateGroups = AnalysisUpdateGroupsMap[analysisName];
		return IndexedUpdateGroup.AllGroups.Where((IndexedUpdateGroup updateGroup) => analysisUpdateGroups.Contains(updateGroup.Name));
	}

	internal static string GetPendingTenantIdsForRefeed(ITenantDatabaseRepository tenantRepository, string analysisName)
	{
		IEnumerable<IndexedUpdateGroup> analysisUpdateGroups = GetAnalysisUpdateGroups(analysisName);
		if (!analysisUpdateGroups.Any())
		{
			ULS.SendTraceTag(5579778u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.High, "No update groups registered for analysis {0}", analysisName);
			return string.Empty;
		}
		List<Guid> list = new List<Guid>();
		ISearchTenantDatabase searchTenantDatabase = tenantRepository[IndexSystemIndexType.FastServer];
		foreach (SearchTenantInfo item in searchTenantDatabase.GetAll())
		{
			if (item.PendingUpdateGroups.Overlaps(analysisUpdateGroups))
			{
				list.Add(item.TenantId);
			}
		}
		LogTenantRefeedList("Scheduled", analysisName, list);
		return SerializeTenantRefeedList(list);
	}

	internal static void ClearTenantsFromRefeedList(ITenantDatabaseRepository tenantRepository, string analysisName, string tenants)
	{
		IEnumerable<IndexedUpdateGroup> analysisUpdateGroups = GetAnalysisUpdateGroups(analysisName);
		if (string.IsNullOrEmpty(tenants) || !analysisUpdateGroups.Any())
		{
			return;
		}
		List<Guid> list = DeserializeTenantRefeedList(tenants);
		ISearchTenantDatabase searchTenantDatabase = tenantRepository[IndexSystemIndexType.FastServer];
		foreach (Guid item in list)
		{
			SearchTenantInfo searchTenantInfo = searchTenantDatabase[item];
			if (searchTenantInfo == null)
			{
				ULS.SendTraceTag(5579779u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.High, "ClearTenantsFromRefeedList: Analysis={0}, Could not retrieve tenantInfo from database for tenant {1}", analysisName, item);
				continue;
			}
			bool flag = false;
			SearchTenantInfo searchTenantInfo2 = new SearchTenantInfo(searchTenantInfo);
			foreach (IndexedUpdateGroup item2 in analysisUpdateGroups)
			{
				if (searchTenantInfo.PendingUpdateGroups.Contains(item2))
				{
					searchTenantInfo2.PendingUpdateGroups.Remove(item2);
					flag = true;
					continue;
				}
				ULS.SendTraceTag(5579780u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "ClearTenantsFromRefeedList: Analysis={0} No pending update group '{1}' for tenant {2}", analysisName, item2.Name, searchTenantInfo.TenantId);
			}
			if (flag)
			{
				searchTenantDatabase.Update(searchTenantInfo2, searchTenantInfo);
			}
		}
		LogTenantRefeedList("Completed", analysisName, list);
	}

	private static void LogTenantRefeedList(string actionType, string analysisName, List<Guid> tenantIds)
	{
		if (tenantIds.Count == 0)
		{
			ULS.SendTraceTag(5579781u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "{0}: TenantRefeed: No tenants to process for {1}", analysisName, actionType);
			return;
		}
		StringBuilder stringBuilder = new StringBuilder();
		int num = 0;
		foreach (Guid tenantId in tenantIds)
		{
			stringBuilder.Append(tenantId);
			num++;
			if (num >= 10)
			{
				ULS.SendTraceTag(4577494u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.High, "{0}: TenantRefeed: {1} refeed of tenants(s) {2}", analysisName, actionType, stringBuilder.ToString());
				stringBuilder.Clear();
				num = 0;
			}
			else
			{
				stringBuilder.Append(", ");
			}
		}
		if (num > 0)
		{
			ULS.SendTraceTag(4577495u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.High, "{0}: TenantRefeed: {1} refeed of tenant(s) {2}", analysisName, actionType, stringBuilder.ToString(0, stringBuilder.Length - 2));
		}
	}

	internal static string SerializeTenantRefeedList(List<Guid> tenantIds)
	{
		MemoryStream memoryStream = null;
		MemoryStream memoryStream2 = null;
		try
		{
			memoryStream2 = new MemoryStream();
			memoryStream = memoryStream2;
			using BinaryWriter binaryWriter = new BinaryWriter(memoryStream2);
			memoryStream2 = null;
			foreach (Guid tenantId in tenantIds)
			{
				binaryWriter.Write(tenantId.ToByteArray());
			}
			byte[] inArray = Compress(memoryStream);
			return Convert.ToBase64String(inArray);
		}
		finally
		{
			memoryStream2?.Dispose();
		}
	}

	internal static List<Guid> DeserializeTenantRefeedList(string serialized, bool throwOnError = true)
	{
		byte[] array = new byte[16];
		List<Guid> list = new List<Guid>();
		byte[] compressed = Convert.FromBase64String(serialized);
		using (MemoryStream memoryStream = DeCompress(compressed))
		{
			while (memoryStream.Position + 16 <= memoryStream.Length)
			{
				memoryStream.Read(array, 0, 16);
				Guid item = new Guid(array);
				list.Add(item);
			}
			if (memoryStream.Position != memoryStream.Length)
			{
				ULS.SendTraceTag(4577498u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Monitorable, "Length of guid string does not sum up correctly. Position={0} Length={1}", memoryStream.Position, memoryStream.Length);
				if (throwOnError)
				{
					throw new ArgumentException("TenantRefeedList: ms.Position != ms.Length");
				}
			}
		}
		return list;
	}

	private static byte[] Compress(MemoryStream input)
	{
		MemoryStream memoryStream = null;
		MemoryStream memoryStream2 = null;
		try
		{
			memoryStream2 = new MemoryStream();
			memoryStream = memoryStream2;
			using (DeflateStream deflateStream = new DeflateStream(memoryStream2, CompressionMode.Compress))
			{
				memoryStream2 = null;
				deflateStream.Write(input.ToArray(), 0, (int)input.Length);
			}
			return memoryStream.ToArray();
		}
		finally
		{
			memoryStream2?.Dispose();
		}
	}

	private static MemoryStream DeCompress(byte[] compressed)
	{
		MemoryStream memoryStream = null;
		MemoryStream memoryStream2 = null;
		MemoryStream result = null;
		try
		{
			memoryStream = new MemoryStream(compressed);
			try
			{
				memoryStream2 = new MemoryStream();
				using (DeflateStream deflateStream = new DeflateStream(memoryStream, CompressionMode.Decompress))
				{
					memoryStream = null;
					deflateStream.CopyTo(memoryStream2);
				}
				memoryStream2.Seek(0L, SeekOrigin.Begin);
				result = memoryStream2;
				memoryStream2 = null;
			}
			finally
			{
				memoryStream2?.Close();
			}
			return result;
		}
		finally
		{
			memoryStream?.Dispose();
		}
	}

	internal static bool ProcessingTablesExists(string analysisName, IEnumerable<SearchDatabase> databases)
	{
		if (!AnalysisImportTableMap.ContainsKey(analysisName))
		{
			return false;
		}
		foreach (string item in AnalysisImportTableMap[analysisName])
		{
			foreach (SearchDatabase database in databases)
			{
				string cmdText = string.Format(CultureInfo.InvariantCulture, "\r\nSELECT COUNT(name) FROM dbo.sysobjects WHERE name LIKE '{0}_Processing'", new object[1] { item });
				using SqlCommand command = new SqlCommand(cmdText);
				int num = 0;
				try
				{
					using SqlDataReader sqlDataReader = database.SqlSession.ExecuteReader(command);
					if (!sqlDataReader.Read())
					{
						continue;
					}
					num = (int)sqlDataReader[0];
					goto IL_00db;
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(8247430u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Monitorable, "TenantMove: Error checking if table {0} for analysis {1} exists : {2}", item, analysisName, ex);
				}
				goto end_IL_0069;
				IL_00db:
				ULS.SendTraceTag(8247431u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "TenantMove: Table exist check succeeded for table {0} for analysis {1}: {2} tables found", item, analysisName, num);
				if (num > 0)
				{
					return true;
				}
				end_IL_0069:;
			}
		}
		return false;
	}

	internal static void RenameImportTablesForAnalysis(string analysisName, IEnumerable<SearchDatabase> databases)
	{
		if (!AnalysisImportTableMap.ContainsKey(analysisName))
		{
			return;
		}
		foreach (string item in AnalysisImportTableMap[analysisName])
		{
			foreach (SearchDatabase database in databases)
			{
				string cmdText = string.Format(CultureInfo.InvariantCulture, "\r\nDECLARE @numrows INT\r\nDECLARE @idx INT\r\nDECLARE @oldname SYSNAME\r\nDECLARE @renamedname SYSNAME\r\n\r\nDECLARE @renamelist TABLE (\r\n  Id INT NOT NULL PRIMARY KEY IDENTITY(1,1),\r\n  originaltablename SYSNAME NOT NULL,\r\n  newtablename SYSNAME  NOT NULL\r\n);\r\n\r\nINSERT INTO @renamelist(originaltablename, newtablename)\r\nSELECT name, name + '_Processing' FROM dbo.sysobjects WHERE name LIKE '{0}'\r\n\r\nSET @numrows=@@ROWCOUNT\r\nSET @idx=0\r\nWHILE @idx<@numrows\r\n  BEGIN\r\n    SET @idx = @idx + 1\r\n    SELECT @oldname=originaltablename, @renamedname=newtablename FROM @renamelist WHERE Id=@idx\r\n    EXEC ('sp_rename @objname = N''dbo.' + @oldname + ''', @newname = N''' + @renamedname + '''')\r\n  END", new object[1] { item });
				using SqlCommand command = new SqlCommand(cmdText);
				try
				{
					database.SqlSession.ExecuteNonQuery(command);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(8247432u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Monitorable, "TenantMove: Error renaming table {0} for analysis {1} : {2}", item, analysisName, ex);
					goto end_IL_0068;
				}
				ULS.SendTraceTag(8247433u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "TenantMove: Table rename succeeded for table {0} for analysis {1}", item, analysisName);
				end_IL_0068:;
			}
		}
	}

	internal static void DropImportTablesForAnalysis(string analysisName, IEnumerable<SearchDatabase> databases)
	{
		if (!AnalysisImportTableMap.ContainsKey(analysisName))
		{
			return;
		}
		foreach (string item in AnalysisImportTableMap[analysisName])
		{
			foreach (SearchDatabase database in databases)
			{
				string cmdText = string.Format(CultureInfo.InvariantCulture, "\r\nDECLARE @numrows INT\r\nDECLARE @idx INT\r\nDECLARE @deletetablename SYSNAME\r\n\r\nDECLARE @deletelist TABLE (\r\n  Id INT NOT NULL PRIMARY KEY IDENTITY(1,1),\r\n  tablename SYSNAME NOT NULL\r\n);\r\n\r\nINSERT INTO @deletelist(tablename)\r\nSELECT name FROM dbo.sysobjects WHERE name LIKE '{0}_Processing'\r\n\r\nSET @numrows=@@ROWCOUNT\r\nSET @idx=0\r\nWHILE @idx<@numrows\r\n  BEGIN\r\n    SET @idx = @idx + 1\r\n    SELECT @deletetablename=tablename FROM @deletelist WHERE Id=@idx\r\n    EXEC ('DROP TABLE dbo.' + @deletetablename)\r\n  END", new object[1] { item });
				using SqlCommand command = new SqlCommand(cmdText);
				try
				{
					database.SqlSession.ExecuteNonQuery(command);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(8247434u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Monitorable, "TenantMove: Error dropping table {0} for analysis {1} : {2}", item, analysisName, ex);
					goto end_IL_0068;
				}
				ULS.SendTraceTag(8247435u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "TenantMove: Drop table succeeded for table {0} for analysis {1}", item, analysisName);
				end_IL_0068:;
			}
		}
	}
}

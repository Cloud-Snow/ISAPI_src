using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Linq;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Analytics;
using Microsoft.Office.Server.Search.Analytics.ContentPushStore;
using Microsoft.Office.Server.Search.Analytics.SignalStore;

namespace Microsoft.Office.Server.Search.Administration;

internal static class LinksStoreRefactoringUtil
{
	internal static readonly Dictionary<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType, string> TableNames = new Dictionary<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType, string>
	{
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.SearchAlerts,
			"MSSSearchAlertsDocumentInfo"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.SearchAnalytics,
			"MSSSearchAnalytics"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.BuzzCounts,
			"MSSBuzzCounts"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Follows,
			"MSSFollows"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Tags,
			"MSSTags"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Infeed,
			"MSSInfeed"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushMappingMap,
			"MSSCPIdMappingMap_v1"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushMappingAllocations,
			"MSSCPIdMappingAllocations_v1"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushStatus,
			"MSSCPStatus_v1"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushQueue,
			"MSSCPProcessingQueue_v1"
		}
	};

	internal static Dictionary<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType, string> DynamicTaskTypeTableNames;

	internal static List<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType> MoveTaskTypes = new List<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType>();

	internal static readonly Dictionary<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType, string> IdColumnNames = new Dictionary<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType, string>
	{
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.SearchAlerts,
			"ID"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.SearchAnalytics,
			"RowId"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.BuzzCounts,
			"Id"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Follows,
			"Id"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Tags,
			"Id"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Infeed,
			"Id"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushMappingMap,
			"InternalId"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushMappingAllocations,
			"Start"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushStatus,
			"InternalId"
		},
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushQueue,
			"FifoId"
		}
	};

	internal static string GetRefactoringTempTableNameForTableName(string tableName)
	{
		return tableName + "RefactoringTemp";
	}

	internal static void DiscoverLinksStoreMoveTaskTypes(IEnumerable<LinksStore> refStores)
	{
		if (refStores == null)
		{
			throw new Exception("DiscoverLinksStoreMoveTaskTypes: reference stores is null");
		}
		List<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType> list = new List<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType>();
		list.Add(Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.SearchAnalytics);
		list.Add(Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.SearchAlerts);
		MoveTaskTypes = list;
		Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType[] source = new Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType[8]
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.BuzzCounts,
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Follows,
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Tags,
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Infeed,
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushMappingMap,
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushMappingAllocations,
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushStatus,
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushQueue
		};
		IEnumerable<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType> enumerable = source.Where((Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType taskType) => refStores.Any((LinksStore refStore) => SqlTableExists(refStore, TableNames[taskType])));
		MoveTaskTypes.AddRange(enumerable);
		DynamicTaskTypeTableNames = new Dictionary<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType, string>();
		foreach (Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType item in enumerable)
		{
			DynamicTaskTypeTableNames[item] = TableNames[item];
		}
		ULS.SendTraceTag(8255520u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Discovered MoveTaskTypes {0}", MoveTaskTypes.Select((Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType type) => type.ToString()).Aggregate((string str, string type) => str + ", " + type));
	}

	internal static void EnsureTablesExistForTaskTypes(IEnumerable<LinksStore> linksStores, IEnumerable<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType> taskTypes)
	{
		if (linksStores == null)
		{
			throw new Exception("LinksStores is null!");
		}
		if (taskTypes == null)
		{
			throw new Exception("taskTypes is null!");
		}
		IEnumerable<Microsoft.Office.Server.Search.Analytics.SignalStore.LinksStoreWrapper> enumerable = linksStores.Select((LinksStore linksStore) => new Microsoft.Office.Server.Search.Analytics.SignalStore.LinksStoreWrapper(linksStore));
		foreach (Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType taskType in taskTypes)
		{
			switch (taskType)
			{
			case Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.BuzzCounts:
			{
				Microsoft.Office.Server.Search.Analytics.BuzzCountTableAndSprocsHelper buzzCountTableAndSprocsHelper = new Microsoft.Office.Server.Search.Analytics.BuzzCountTableAndSprocsHelper(enumerable);
				buzzCountTableAndSprocsHelper.CreateBuzzCountsTablesAndSprocs();
				break;
			}
			case Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Follows:
			{
				Microsoft.Office.Server.Search.Analytics.FollowsTableAndSprocsHelper followsTableAndSprocsHelper = new Microsoft.Office.Server.Search.Analytics.FollowsTableAndSprocsHelper(enumerable);
				followsTableAndSprocsHelper.CreateObjects();
				break;
			}
			case Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Tags:
			{
				Microsoft.Office.Server.Search.Analytics.TagsTableAndSprocsHelper tagsTableAndSprocsHelper = new Microsoft.Office.Server.Search.Analytics.TagsTableAndSprocsHelper(enumerable);
				tagsTableAndSprocsHelper.CreateObjects();
				break;
			}
			case Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Infeed:
			{
				Microsoft.Office.Server.Search.Analytics.InfeedTableAndSprocsHelper infeedTableAndSprocsHelper = new Microsoft.Office.Server.Search.Analytics.InfeedTableAndSprocsHelper(enumerable);
				infeedTableAndSprocsHelper.CreateInfeedTablesAndSprocs();
				break;
			}
			case Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushMappingMap:
			case Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushMappingAllocations:
			case Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushStatus:
			case Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushQueue:
				foreach (LinksStore linksStore in linksStores)
				{
					Microsoft.Office.Server.Search.Analytics.ContentPushStore.ContentPushStore.TryCreateContentPushTablesAndSprocsForLinksStore(linksStore);
				}
				break;
			}
		}
	}

	internal static bool SqlTableExists(LinksStore linksStore, string sqlTableName)
	{
		string commandText = string.Format(CultureInfo.InvariantCulture, "\r\n                IF EXISTS (SELECT * FROM sysobjects WHERE id = object_id(N'dbo.' + N'{0}') AND OBJECTPROPERTY(id, N'IsUserTable') = 1) SELECT 0                 \r\n                ELSE SELECT -1                 \r\n                ", new object[1] { sqlTableName });
		int returnValue = 0;
		if (!GetSingleValueFromQuery(linksStore.Database.SqlSession, commandText, 10, ref returnValue) || returnValue == -1)
		{
			return false;
		}
		return true;
	}

	internal static bool GetSingleValueFromQuery<T>(SqlSession sqlSession, string commandText, int timeout, ref T returnValue)
	{
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			sqlCommand.CommandType = CommandType.Text;
			sqlCommand.CommandText = commandText;
			sqlCommand.CommandTimeout = timeout;
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			sqlDataReader.Read();
			if (!sqlDataReader.HasRows || sqlDataReader.IsDBNull(0))
			{
				return false;
			}
			object value = sqlDataReader.GetValue(0);
			if (value is DBNull)
			{
				return false;
			}
			returnValue = (T)value;
		}
		return true;
	}

	internal static void ExecuteSqlForLinksStoreDynamicTables(SqlSession lnkStore, Func<string, string> queryFunction)
	{
		if (!DynamicTaskTypeTableNames.Any())
		{
			return;
		}
		string text = "";
		foreach (KeyValuePair<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType, string> dynamicTaskTypeTableName in DynamicTaskTypeTableNames)
		{
			string value = dynamicTaskTypeTableName.Value;
			text += queryFunction(value);
		}
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			sqlCommand.CommandType = CommandType.Text;
			sqlCommand.CommandText = text;
			sqlCommand.CommandTimeout = 10;
			lnkStore.ExecuteNonQuery(sqlCommand);
		}
		ULS.SendTraceTag(8255521u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Executed SQL from {0} for dynamic tables on server {1}", queryFunction.Method.Name, lnkStore.ToString());
	}

	internal static void ExecuteCreateIndexesForDynamicTemporaryTables(SqlSession lnkStore)
	{
		if (!DynamicTaskTypeTableNames.Any())
		{
			return;
		}
		string text = "";
		foreach (KeyValuePair<Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType, string> dynamicTaskTypeTableName in DynamicTaskTypeTableNames)
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType key = dynamicTaskTypeTableName.Key;
			string value = dynamicTaskTypeTableName.Value;
			text += GetCreateIndexesForDynamicTemporaryTablesSql(key, value);
		}
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			sqlCommand.CommandType = CommandType.Text;
			sqlCommand.CommandText = text;
			sqlCommand.CommandTimeout = 10;
			lnkStore.ExecuteNonQuery(sqlCommand);
		}
		ULS.SendTraceTag(8255522u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Executed SQL Creating indexes for dynamic temporary tables on server {1}", lnkStore.ToString());
	}

	private static string GetCreateIndexesForDynamicTemporaryTablesSql(Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType taskType, string tableName)
	{
		string refactoringTempTableNameForTableName = GetRefactoringTempTableNameForTableName(tableName);
		return taskType switch
		{
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.BuzzCounts => Microsoft.Office.Server.Search.Analytics.BuzzCountsSqlScripts.CreateClusteredIndexOnBuzzCountsId(refactoringTempTableNameForTableName) + Microsoft.Office.Server.Search.Analytics.BuzzCountsSqlScripts.CreateIndexOnBuzzCountsTimestamp(refactoringTempTableNameForTableName) + Microsoft.Office.Server.Search.Analytics.BuzzCountsSqlScripts.CreateIndexOnBuzzCountsPartitionBucket(refactoringTempTableNameForTableName) + Microsoft.Office.Server.Search.Analytics.BuzzCountsSqlScripts.CreateIndexOnBuzzCountsUrlTenantIdHash(refactoringTempTableNameForTableName), 
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Follows => Microsoft.Office.Server.Search.Analytics.FollowsSqlScripts.CreateClusteredIndexOnFollowsId(refactoringTempTableNameForTableName) + Microsoft.Office.Server.Search.Analytics.FollowsSqlScripts.CreateIndexOnFollowsTenantIdActor(refactoringTempTableNameForTableName) + Microsoft.Office.Server.Search.Analytics.FollowsSqlScripts.CreateIndexOnFollowsPartitionBucket(refactoringTempTableNameForTableName), 
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Tags => Microsoft.Office.Server.Search.Analytics.TagsSqlScripts.CreateClusteredIndexOnTagsId(refactoringTempTableNameForTableName) + Microsoft.Office.Server.Search.Analytics.TagsSqlScripts.CreateIndexOnTagsUrlTenantIdHash(refactoringTempTableNameForTableName) + Microsoft.Office.Server.Search.Analytics.TagsSqlScripts.CreateIndexOnTagsPartitionBucket(refactoringTempTableNameForTableName), 
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.Infeed => Microsoft.Office.Server.Search.Analytics.InfeedSqlScripts.CreateClusteredIndexOnInfeedId(refactoringTempTableNameForTableName) + Microsoft.Office.Server.Search.Analytics.InfeedSqlScripts.CreateIndexOnInfeedTimestamp(refactoringTempTableNameForTableName) + Microsoft.Office.Server.Search.Analytics.InfeedSqlScripts.CreateIndexOnInfeedTenantActor(refactoringTempTableNameForTableName) + Microsoft.Office.Server.Search.Analytics.InfeedSqlScripts.CreateIndexOnInfeedPartitionBucket(refactoringTempTableNameForTableName), 
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushMappingMap => "\r\n                CREATE UNIQUE INDEX MSSCPIdMappingMap_v1_Tenant_External ON [" + refactoringTempTableNameForTableName + "] (ExternalId, TenantId)\r\n                ", 
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushMappingAllocations => "", 
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushStatus => "", 
			Microsoft.Office.Server.Search.Administration.LinksStoreMoveTaskExecutor.MoveTaskType.ContentPushQueue => "\r\n                CREATE CLUSTERED INDEX [FifoIdx] ON [dbo].[" + refactoringTempTableNameForTableName + "]\r\n                (\r\n                    [FifoId]\r\n                ) ON [PRIMARY]\r\n                ", 
			_ => throw new ArgumentException("Invalid task type, could not create createIndexes SQL query string"), 
		};
	}

	public static string GetCreateTempTablesSql(string tableName)
	{
		return "\r\nIF EXISTS (SELECT * FROM sysobjects\r\nWHERE id = object_id(N'dbo.' + N'" + tableName + "RefactoringTemp') AND OBJECTPROPERTY(id, N'IsUserTable') = 1)\r\nDROP TABLE dbo." + tableName + "RefactoringTemp\r\nSELECT * INTO dbo." + tableName + "RefactoringTemp FROM dbo." + tableName + " WHERE 1 = 2";
	}

	public static string GetCommitTempTablesSql(string tableName)
	{
		return "\r\nIF EXISTS (SELECT * FROM sysobjects\r\n               WHERE id = object_id(N'dbo.' + N'" + tableName + "RefactoringTemp') AND OBJECTPROPERTY(id, N'IsUserTable') = 1)\r\nBEGIN\r\n    IF EXISTS (SELECT * FROM sysobjects\r\n        WHERE id = object_id(N'dbo.' + N'" + tableName + "') AND OBJECTPROPERTY(id, N'IsUserTable') = 1)\r\n    EXEC sp_rename '" + tableName + "', '" + tableName + "RefactoringBackup'\r\n    EXEC sp_rename '" + tableName + "RefactoringTemp', '" + tableName + "'\r\nEND";
	}

	public static string GetCleanupTempTablesSql(string tableName)
	{
		return "\r\nIF EXISTS (SELECT * FROM sysobjects\r\n        WHERE id = object_id(N'dbo.' + N'" + tableName + "RefactoringBackup') AND OBJECTPROPERTY(id, N'IsUserTable') = 1)\r\nDROP TABLE dbo." + tableName + "RefactoringBackup";
	}

	public static string GetRollbackTempTablesSql(string tableName)
	{
		return "\r\nIF EXISTS (SELECT * FROM sysobjects\r\n    WHERE id = object_id(N'dbo.' + N'" + tableName + "RefactoringBackup') AND OBJECTPROPERTY(id, N'IsUserTable') = 1)\r\nBEGIN\r\n    IF EXISTS (SELECT * FROM sysobjects\r\n            WHERE id = object_id(N'dbo.' + N'" + tableName + "') AND OBJECTPROPERTY(id, N'IsUserTable') = 1)\r\n        DROP TABLE dbo." + tableName + "\r\n        EXEC sp_rename '" + tableName + "RefactoringBackup', '" + tableName + "'\r\nEND\r\n\r\nIF EXISTS (SELECT * FROM sysobjects\r\n        WHERE id = object_id(N'dbo.' + N'" + tableName + "RefactoringTemp') AND OBJECTPROPERTY(id, N'IsUserTable') = 1)\r\n    DROP TABLE dbo." + tableName + "RefactoringTemp";
	}

	public static string GetTruncateDynamicTablesSql(string tableName)
	{
		return "\r\nTRUNCATE TABLE dbo." + tableName;
	}
}

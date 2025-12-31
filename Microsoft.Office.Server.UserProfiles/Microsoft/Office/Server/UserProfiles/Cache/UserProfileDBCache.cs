using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Reflection;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.ObjectCache;

namespace Microsoft.Office.Server.UserProfiles.Cache;

internal class UserProfileDBCache : Microsoft.Office.Server.UserProfiles.Cache.DBCache
{
	private const string PROFILE_GetBulkUserProfileDataByKeyColumn = "profile_GetBulkUserProfileDataByKeyColumn";

	private const string PROFILE_GetCorePropertyInfo = "profile_GetCorePropertyInfo";

	protected const string SprocPropertyID = "PropertyID";

	protected const string SprocPropertyName = "PropertyName";

	protected const string SprocPropertyVal = "PropertyVal";

	protected const string SprocIsSection = "IsSection";

	protected const string SprocLookupValue = "LookupValue";

	protected Hashtable m_PartitionDataMap;

	internal string m_AllPropertyIDs;

	internal UserProfileDBCache(Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication, object itemCreationCookie)
		: base(userProfileApplication, "UserProfile_Full", typeof(Microsoft.Office.Server.UserProfiles.Cache.UserData), itemCreationCookie, PriorityType.High, 268435456uL)
	{
		m_PartitionDataMap = new Hashtable(StringComparer.OrdinalIgnoreCase);
	}

	public override void Dispose()
	{
		base.Dispose();
	}

	internal static List<string> GetExtendedPropertyNamesFor(List<string> columnNames)
	{
		List<string> list = new List<string>();
		if (columnNames == null || columnNames.Count == 0)
		{
			return list;
		}
		foreach (string columnName in columnNames)
		{
			object obj = Microsoft.Office.Server.UserProfiles.Cache.DBCache.UserProfileTable_ExtendedPropertyMapping[columnName];
			if (obj != null)
			{
				list.Add(obj.ToString());
			}
			else
			{
				list.Add(columnName);
			}
		}
		return list;
	}

	protected DateTime GetLatestDBChangeTime()
	{
		return Microsoft.Office.Server.UserProfiles.Cache.DBCache.GetCurrentSystemTime();
	}

	protected override bool InitializeNewPartition(Guid partitionID)
	{
		Microsoft.Office.Server.UserProfiles.Cache.PartitionData partitionData = InitPartitionInfo(partitionID);
		if (partitionData == null)
		{
			return false;
		}
		m_PartitionDataMap.Add(partitionID, partitionData);
		if (string.IsNullOrEmpty(m_AllPropertyIDs))
		{
			m_AllPropertyIDs = partitionData.m_AllPropertyIDs;
		}
		return true;
	}

	protected Microsoft.Office.Server.UserProfiles.Cache.PartitionData InitPartitionInfo(Guid partitionID)
	{
		long num = 0L;
		string text = null;
		bool flag = false;
		Microsoft.Office.Server.UserProfiles.Cache.PartitionData partitionData = new Microsoft.Office.Server.UserProfiles.Cache.PartitionData();
		StringBuilder stringBuilder = new StringBuilder();
		StringBuilder stringBuilder2 = new StringBuilder();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string schemaName;
			SqlSession profileDatabaseSqlSession = GetProfileDatabaseSqlSession(partitionID, out schemaName);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(schemaName, "profile_GetCorePropertyInfo");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				while (sqlDataReader != null && sqlDataReader.Read())
				{
					if (!Microsoft.Office.Server.UserProfiles.Cache.DBCache.GetSafeBool(sqlDataReader["IsSection"]))
					{
						num = (long)sqlDataReader["PropertyID"];
						text = (string)sqlDataReader["PropertyName"];
						text = text.Trim();
						partitionData.m_PropertyIdToNameMapForPartition.Add(num, text);
						partitionData.m_PropertyNameToIdMapForPartition.Add(text, num);
					}
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1681220980u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}::GetPropertyNameIdMapForPartition(): {1}.", GetType(), ex);
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs45"), new object[1] { GetType() }), ex);
			}
		}
		if (partitionData.m_PropertyNameToIdMapForPartition == null || partitionData.m_PropertyNameToIdMapForPartition.Count == 0)
		{
			ULS.SendTraceTag(5904336u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Did not find any properties for partition [Id={0}] to construct PropertyIdToName map.", partitionID);
			return null;
		}
		foreach (string extendedPropName in m_ExtendedPropNames)
		{
			if (extendedPropName != null && partitionData.m_PropertyNameToIdMapForPartition.ContainsKey(extendedPropName))
			{
				num = (long)partitionData.m_PropertyNameToIdMapForPartition[extendedPropName];
				stringBuilder.Append(num);
				stringBuilder.Append(";");
			}
		}
		foreach (string allPropertyName in m_AllPropertyNames)
		{
			if (allPropertyName != null && partitionData.m_PropertyNameToIdMapForPartition.ContainsKey(allPropertyName))
			{
				num = (long)partitionData.m_PropertyNameToIdMapForPartition[allPropertyName];
				stringBuilder2.Append(num);
				stringBuilder2.Append(";");
			}
		}
		partitionData.m_ExtendedPropertyIDs = stringBuilder.ToString();
		partitionData.m_AllPropertyIDs = stringBuilder2.ToString();
		return partitionData;
	}

	protected Microsoft.Office.Server.UserProfiles.Cache.PartitionData GetPartitionData(Guid partitionID)
	{
		Microsoft.Office.Server.UserProfiles.Cache.PartitionData partitionData = (Microsoft.Office.Server.UserProfiles.Cache.PartitionData)m_PartitionDataMap[partitionID];
		if (partitionData == null)
		{
			ULS.SendTraceTag(1681220981u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, StringResourceManager.GetString("Exception_UserProfile_cs48"), GetType());
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs48"), new object[1] { GetType() }));
		}
		return partitionData;
	}

	protected void FillDBItemExtendedPropsFromSqlRecord(SqlDataReader dr, ref List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> itemList, Hashtable recordIDToObjectMap, Microsoft.Office.Server.UserProfiles.Cache.PartitionData partitionData)
	{
		if (itemList == null || itemList.Count == 0 || dr == null)
		{
			return;
		}
		long num = 0L;
		int num2 = -1;
		string text = null;
		object obj = null;
		try
		{
			while (dr != null && dr.Read())
			{
				num2 = -1;
				long num3 = (long)dr[m_MainPrimaryKeyColumnName];
				num = (long)dr["PropertyID"];
				obj = dr["PropertyVal"];
				if (obj.GetType() == typeof(DBNull))
				{
					obj = null;
				}
				text = partitionData.m_PropertyIdToNameMapForPartition[num].ToString();
				if (text != null)
				{
					num2 = m_ExtendedPropNames.IndexOf(text);
				}
				if (num2 == -1)
				{
					continue;
				}
				object obj2 = recordIDToObjectMap[num3];
				if (obj2 != null)
				{
					MethodInfo methodInfo = m_SetMethodListExtendedProps[num2];
					if (methodInfo != null)
					{
						methodInfo.Invoke(obj2, new object[1] { obj });
					}
				}
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1681220982u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}::GetDBItemsFromSecondaryKey(): {1}.", GetType(), ex);
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs45"), new object[1] { GetType() }), ex);
		}
	}

	public override List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> GetBulk(Microsoft.Office.Server.UserProfiles.Cache.IDBCacheSearchCriteria searchCriteria, IList keyValues)
	{
		return GetBulk(searchCriteria, keyValues, respectUserNotFoundCache: false);
	}

	internal List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> GetBulk(Microsoft.Office.Server.UserProfiles.Cache.IDBCacheSearchCriteria searchCriteria, IList keyValues, bool respectUserNotFoundCache)
	{
		if (respectUserNotFoundCache)
		{
			List<object> list = new List<object>();
			foreach (object keyValue in keyValues)
			{
				if (keyValue is string text && Microsoft.Office.Server.Administration.UserProfileServiceProxy.CheckProfileNotFoundCache(m_ApplicationId, searchCriteria.PartitionID, searchCriteria.SearchColumn + text))
				{
					list.Add(null);
				}
				else
				{
					list.Add(keyValue);
				}
			}
			keyValues = list;
		}
		List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> itemList = base.GetBulk(searchCriteria, keyValues);
		if (searchCriteria is Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria { AllowAlternateAccountName: false } userSearchCriteria && itemList != null && itemList.Count > 0)
		{
			EnsureMasterRecords(userSearchCriteria, ref itemList);
		}
		for (int i = 0; i < keyValues.Count; i = checked(i + 1))
		{
			if ((itemList == null || itemList.Count == 0 || itemList.Count <= i || itemList[i] == null) && keyValues[i] is string text2)
			{
				Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.AddToProfileNotFoundCache(m_ApplicationId, searchCriteria.PartitionID, searchCriteria.SearchColumn + text2);
			}
		}
		return itemList;
	}

	protected override bool IsBulkGetSupported(string columnName)
	{
		return columnName != "SID";
	}

	protected override void GetBulkDBItemsByKey(string keyName, Guid partitionID, Hashtable keyValueToIndexMap, string strKeyValues, ref List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> itemsList)
	{
		if (string.IsNullOrEmpty(keyName))
		{
			throw new ArgumentNullException("keyName");
		}
		if (keyValueToIndexMap == null)
		{
			throw new ArgumentNullException("keyValueToIndexMap");
		}
		if (string.IsNullOrEmpty(strKeyValues))
		{
			throw new ArgumentNullException("strKeyValues");
		}
		Microsoft.Office.Server.UserProfiles.Cache.PartitionData partitionData = GetPartitionData(partitionID);
		string commandText = "profile_GetBulkUserProfileDataByKeyColumn".Replace("KeyColumn", keyName);
		using (new Microsoft.Office.Server.UserProfiles.UserProfileRequestCounter(PCID.ProfileCacheMiss, PCID.AverageProfileCacheMissDuration, PCID.BaseAverageProfileCacheMissDuration))
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string schemaName;
			SqlSession profileDatabaseSqlSession = GetProfileDatabaseSqlSession(partitionID, out schemaName);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(schemaName, commandText);
			sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
			sqlCommand.Parameters.Add("@KeyValue", SqlDbType.NVarChar, 4000).Value = strKeyValues.ToString();
			sqlCommand.Parameters.Add("@ExtendedPropertyIDs", SqlDbType.NVarChar, 4000).Value = partitionData.m_ExtendedPropertyIDs;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				while (sqlDataReader != null && sqlDataReader.Read())
				{
					int count = keyValueToIndexMap.Count;
					object obj = sqlDataReader["LookupValue"];
					count = ((!(obj is string)) ? ((int)keyValueToIndexMap[obj]) : ((int)keyValueToIndexMap[obj.ToString().ToUpperInvariant()]));
					if (count >= keyValueToIndexMap.Count)
					{
						throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs45"), new object[1] { GetType() }));
					}
					itemsList[count] = FillDBItemFromSqlRecord(sqlDataReader);
					ULS.SendTraceTag(6350088u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}: PartitionId: {1}. Retrieved record from database for search key {2}", GetType().Name, partitionID, keyName);
				}
				if (sqlDataReader.NextResult())
				{
					Hashtable hashtable = new Hashtable();
					foreach (Microsoft.Office.Server.UserProfiles.Cache.UserData items in itemsList)
					{
						if (items != null)
						{
							hashtable[items.RecordID] = items;
						}
					}
					FillDBItemExtendedPropsFromSqlRecord(sqlDataReader, ref itemsList, hashtable, partitionData);
				}
				else
				{
					ULS.SendTraceTag(1681220983u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}::GetBulkDBItemsByKey(): Extended properties result set not found.", GetType());
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1681220984u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}::GetDBItemsFromSecondaryKey(): {1}.", GetType(), ex);
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs45"), new object[1] { GetType() }), ex);
			}
		}
	}

	protected override Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem GetDBItemByKey(string keyName, Guid partitionID, object keyValue)
	{
		if (keyValue == null)
		{
			throw new ArgumentNullException("keyValue");
		}
		bool flag = false;
		Microsoft.Office.Server.UserProfiles.Cache.PartitionData partitionData = (Microsoft.Office.Server.UserProfiles.Cache.PartitionData)m_PartitionDataMap[partitionID];
		string text = "profile_GetBulkUserProfileDataByKeyColumn".Replace("KeyColumn", keyName);
		if (keyName.Equals("SID"))
		{
			flag = true;
			text = text.Replace("Bulk", string.Empty);
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string schemaName;
		SqlSession profileDatabaseSqlSession = GetProfileDatabaseSqlSession(partitionID, out schemaName);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(schemaName, text);
		sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
		if (flag)
		{
			sqlCommand.Parameters.Add("@KeyValue", SqlDbType.VarBinary, 512).Value = keyValue;
		}
		else
		{
			sqlCommand.Parameters.Add("@KeyValue", SqlDbType.VarChar, 4000).Value = keyValue.ToString();
		}
		sqlCommand.Parameters.Add("@ExtendedPropertyIDs", SqlDbType.NVarChar, 4000).Value = partitionData.m_ExtendedPropertyIDs;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem iDBCacheItem = null;
		try
		{
			using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
			{
				if (sqlDataReader != null && sqlDataReader.Read())
				{
					iDBCacheItem = FillDBItemFromSqlRecord(sqlDataReader);
				}
				if (iDBCacheItem != null && sqlDataReader.NextResult())
				{
					Hashtable hashtable = new Hashtable();
					List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> itemList = new List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem>();
					hashtable.Add(iDBCacheItem.OtherPrimaryKey, iDBCacheItem);
					itemList.Add(iDBCacheItem);
					FillDBItemExtendedPropsFromSqlRecord(sqlDataReader, ref itemList, hashtable, partitionData);
				}
			}
			return iDBCacheItem;
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1681220985u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}::GetDBItemsFromSecondaryKey(): {1}.", GetType(), ex);
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs45"), new object[1] { GetType() }), ex);
		}
	}

	private void EnsureMasterRecords(Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria searchCriteria, ref List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> itemList)
	{
		if (searchCriteria == null)
		{
			throw new ArgumentNullException("searchCriteria");
		}
		if (itemList == null || itemList.Count == 0)
		{
			throw new ArgumentNullException("itemList");
		}
		if (searchCriteria.AllowAlternateAccountName)
		{
			return;
		}
		List<long> list = new List<long>();
		List<int> list2 = new List<int>();
		Hashtable hashtable = new Hashtable();
		int num = 0;
		foreach (Microsoft.Office.Server.UserProfiles.Cache.UserData item in itemList)
		{
			if (item == null)
			{
				continue;
			}
			if (item.RecordID != item.MasterRecordID)
			{
				try
				{
					hashtable.Add(item.MasterRecordID, num);
					list.Add(item.MasterRecordID);
				}
				catch (ArgumentException)
				{
					list2.Add(num);
				}
			}
			num = checked(num + 1);
		}
		if (hashtable.Keys.Count == 0)
		{
			return;
		}
		Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria searchCriteria2 = new Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria(m_MainPrimaryKeyColumnName, searchCriteria.PartitionID, searchCriteria.CorrelationID, list);
		List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> bulk = ((Microsoft.Office.Server.UserProfiles.Cache.IDBCache)this).GetBulk((Microsoft.Office.Server.UserProfiles.Cache.IDBCacheSearchCriteria)searchCriteria2, (IList)list);
		foreach (Microsoft.Office.Server.UserProfiles.Cache.UserData item2 in bulk)
		{
			if (item2 != null)
			{
				num = (int)hashtable[item2.RecordID];
				if (num < 0 || num >= itemList.Count)
				{
					throw new InvalidOperationException();
				}
				if (itemList[num] != null)
				{
					itemList[num].Dispose();
				}
				itemList[num] = item2;
			}
		}
		foreach (int item3 in list2)
		{
			long masterRecordID = ((Microsoft.Office.Server.UserProfiles.Cache.UserData)itemList[item3]).MasterRecordID;
			itemList[item3] = itemList[(int)hashtable[masterRecordID]];
		}
	}

	protected override Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem DoCacheLookup(string searchColumn, Guid partitionID, string keyValueString)
	{
		Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem iDBCacheItem = base.DoCacheLookup(searchColumn, partitionID, keyValueString);
		if (iDBCacheItem == null && string.Equals(searchColumn, "Email", StringComparison.OrdinalIgnoreCase))
		{
			iDBCacheItem = base.DoCacheLookup("SipAddress", partitionID, keyValueString);
		}
		return iDBCacheItem;
	}

	protected override void DBLookForChanges()
	{
		IDictionary<Guid, object> dictionary = null;
		using (m_PartitionListLock.AcquireReaderLock())
		{
			dictionary = new Dictionary<Guid, object>();
			foreach (Guid key2 in m_PartitionDataMap.Keys)
			{
				dictionary.Add(key2, (Microsoft.Office.Server.UserProfiles.Cache.PartitionData)m_PartitionDataMap[key2]);
			}
		}
		foreach (KeyValuePair<Guid, object> item in dictionary)
		{
			Guid key = item.Key;
			Microsoft.Office.Server.UserProfiles.Cache.PartitionData partitionData = (Microsoft.Office.Server.UserProfiles.Cache.PartitionData)item.Value;
			List<object> list = null;
			do
			{
				list = GetChangedDBItemsPrimaryKeys(key, partitionData.m_TimeOfLatestChangeSeenUTC, partitionData.m_TokenOfLatestChangeSeen, out var latestChangeTimeReturned, out var latestChangeTokenReturned);
				if (list != null)
				{
					using (m_CacheLock.AcquireWriterLock())
					{
						for (int i = 0; i < list.Count; i = checked(i + 1))
						{
							string text = Microsoft.Office.Server.UserProfiles.Cache.DBCache.PKToString(list[i]);
							ULS.SendTraceTag(2888650u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfileDBCache.DBLookForChanges: Deleting from cache {0}", text);
							SPCache.Cache.Delete(m_CacheType, text);
						}
					}
				}
				partitionData.m_TimeOfLatestChangeSeenUTC = latestChangeTimeReturned;
				partitionData.m_TokenOfLatestChangeSeen = latestChangeTokenReturned;
			}
			while (list != null && list.Count >= 900);
		}
	}

	protected override void DBRefreshCache()
	{
	}

	protected List<object> GetChangedDBItemsPrimaryKeys(Guid partitionID, DateTime timeWhenLastChangeSeen, long tokenWhenLastChangeSeen, out DateTime latestChangeTimeReturned, out long latestChangeTokenReturned)
	{
		ULS.SendTraceTag(1901787u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfileDBCache.GetChangedDBItemsPrimaryKeys: m_AllPropertyIDs = {0}", m_AllPropertyIDs);
		latestChangeTimeReturned = GetLatestDBChangeTime();
		latestChangeTokenReturned = 0L;
		List<object> list = null;
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string schemaName;
			SqlSession profileDatabaseSqlSession = GetProfileDatabaseSqlSession(partitionID, out schemaName);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(schemaName, "profile_GetChangedUsers");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
			if (tokenWhenLastChangeSeen > 0)
			{
				sqlCommand.Parameters.Add("@MinEventId", SqlDbType.BigInt).Value = checked(tokenWhenLastChangeSeen + 1);
			}
			else
			{
				sqlCommand.Parameters.Add("@MinEventTime", SqlDbType.DateTime).Value = timeWhenLastChangeSeen;
			}
			sqlCommand.Parameters.Add("@ChangeTypeMask", SqlDbType.Int).Value = 15;
			sqlCommand.Parameters.Add("@ObjectTypeMask", SqlDbType.Int).Value = 257;
			sqlCommand.Parameters.Add("@PropertyIDs", SqlDbType.NVarChar, 4000).Value = m_AllPropertyIDs;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader != null)
				{
					list = new List<object>();
					while (sqlDataReader.Read())
					{
						list.Add(GetPrimaryKeyFromSqlRecord(sqlDataReader));
						long num = (long)sqlDataReader["EventId"];
						if (num > latestChangeTokenReturned)
						{
							latestChangeTokenReturned = num;
						}
					}
					if (list.Count > 0)
					{
						ULS.SendTraceTag(1901788u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileDBCache.GetChangedDBItemsPrimaryKeys: changedItemPrimaryKeys.Count={0}", list.Count);
					}
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1681220986u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}::GetChangedDBItemsPrimaryKeys(): {1}.", GetType(), ex);
				throw;
			}
		}
		return list;
	}
}

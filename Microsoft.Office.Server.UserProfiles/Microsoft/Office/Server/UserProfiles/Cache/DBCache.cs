using System;
using System.Collections;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Reflection;
using System.Text;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.ObjectCache;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles.Cache;

internal abstract class DBCache : Microsoft.Office.Server.UserProfiles.Cache.IDBCache, IDisposable
{
	internal const string UserProfileTableName = "UserProfile_Full";

	internal const string RecordIDColumnName = "RecordID";

	internal const string IDColumnName = "ID";

	internal const string SIDColumnName = "SID";

	internal const string PartitionIDColumnName = "PartitionID";

	internal const string UserProfileTable_RecordID = "RecordID";

	internal const string UserProfileTable_UserID = "UserID";

	internal const string UserProfileTable_NTName = "NTName";

	internal const string UserProfileTable_Email = "Email";

	internal const string UserProfileTable_SipAddress = "SipAddress";

	internal const string UserProfileTable_SID = "SID";

	internal const string UserProfileTable_PreferredName = "PreferredName";

	internal const string UserProfileTable_Manager = "Manager";

	internal const string UserProfileTable_LastUpdate = "LastUpdate";

	internal const string UserProfileTable_bDeleted = "bDeleted";

	internal const string UserProfileTable_MasterRecordID = "MasterRecordID";

	internal const string UserProfileTable_ProfileSubtypeID = "ProfileSubtypeID";

	internal const string UserProfileTable_PictureUrl = "PictureUrl";

	internal const string UserProfileExtendedProperty_SID = "SID";

	internal const string UserProfileExtendedProperty_PreferredName = "PreferredName";

	internal const string UserProfileExtendedProperty_Manager = "Manager";

	internal const string UserProfileExtendedProperty_AccountName = "AccountName";

	internal const string UserProfileExtendedProperty_WorkEmail = "WorkEmail";

	internal const string UserProfileExtendedProperty_GUID = "UserProfile_GUID";

	internal const string UserProfileExtendedProperty_SipAddress = "SPS-SipAddress";

	internal const string UserProfileExtendedProperty_Title = "Title";

	internal const string UserProfileExtendedProperty_Department = "Department";

	internal const string UserProfileExtendedProperty_AboutMe = "AboutMe";

	internal const string UserProfileExtendedProperty_PictureUrl = "PictureUrl";

	internal const string UserProfileExtendedProperty_PersonalSpace = "PersonalSpace";

	internal const string UserProfileExtendedProperty_FeedIdentifier = "SPS-FeedIdentifier";

	internal const string UserProfileExtendedProperty_PrivacyActivity = "SPS-PrivacyActivity";

	internal const string UserProfileExtendedProperty_PrivacyPeople = "SPS-PrivacyPeople";

	internal const string UserProfileExtendedProperty_EmailOptin = "SPS-EmailOptin";

	internal const string UserProfileExtendedProperty_StatusNotes = "SPS-StatusNotes";

	internal const string UserProfileExtendedProperty_PersonalSiteCapabilities = "SPS-PersonalSiteCapabilities";

	internal const string UserProfileExtendedProperty_O15FirstRunExperience = "SPS-O15FirstRunExperience";

	internal const string UserProfileExtendedProperty_PersonalSiteInstantiationState = "SPS-PersonalSiteInstantiationState";

	internal const string UserProfileExtendedProperty_PictureTimestamp = "SPS-PictureTimestamp";

	internal const string UserProfileExtendedProperty_PicturePlaceholderState = "SPS-PicturePlaceholderState";

	internal const string UserProfileExtendedProperty_PictureExchangeSyncState = "SPS-PictureExchangeSyncState";

	internal const string UserProfileExtendedProperty_PersonalSiteFirstCreationTime = "SPS-PersonalSiteFirstCreationTime";

	internal const string UserProfileExtendedProperty_PersonalSiteLastCreationTime = "SPS-PersonalSiteLastCreationTime";

	internal const string UserProfileExtendedProperty_PersonalSiteNumberOfRetries = "SPS-PersonalSiteNumberOfRetries";

	internal const string UserProfileExtendedProperty_PersonalSiteFirstCreationError = "SPS-PersonalSiteFirstCreationError";

	internal const string UserProfileExtendedProperty_OfficeGraphEnabled = "OfficeGraphEnabled";

	internal const string UserProfileExtendedProperty_UserType = "SPS-UserType";

	internal const string UserProfileExtendedProperty_HideFromAddressLists = "SPS-HideFromAddressLists";

	internal const string UserProfileExtendedProperty_RecipientTypeDetails = "SPS-RecipientTypeDetails";

	internal const string UserProfileExtendedProperty_DelveFlags = "DelveFlags";

	internal const string UserProfileExtendedProperty_PulseMRUPeople = "PulseMRUPeople";

	internal const string MemberGroupsTable_ID = "ID";

	internal const string MemberGroupsTable_SourceAndSourceReference = "SourceAndSourceReference";

	internal const string MemberGroupsTable_SID = "SID";

	internal const string MemberGroupsTable_Url = "Url";

	internal const string MemberGroupsTable_WebID = "WebID";

	internal const string MemberGroupsTable_DisplayName = "DisplayName";

	internal const string MemberGroupsTable_MailNickName = "MailNickName";

	internal const string MemberGroupsTable_Description = "Description";

	internal const string MemberGroupsTable_Source = "Source";

	internal const string MemberGroupsTable_SourceReference = "SourceReference";

	internal const string MemberGroupsTable_cs_SourceReference = "cs_SourceReference";

	internal const string MemberGroupsTable_MemberCount = "MemberCount";

	internal const string MemberGroupsTable_LastUpdate = "LastUpdate";

	internal const string MemberGroupsTable_Type = "Type";

	internal const string MemberGroupsTable_UserCreated = "UserCreated";

	internal const string MemberGroupsTable_DSGroupType = "DSGroupType";

	internal const string MemberGroupsTable_DataSource = "DataSource";

	internal const string UserMembershipsTable_ID = "ID";

	internal const string UserMembershipsTable_SID = "SID";

	internal const string UserMembershipsTable_RecordID = "RecordID";

	internal const string UserMembershipsTable_MemberGroupID = "MemberGroupID";

	internal const string UserMembershipsTable_GroupType = "GroupType";

	internal const string UserMembershipsTable_GroupTitle = "GroupTitle";

	internal const string UserMembershipsTable_PolicyID = "PolicyId";

	internal const string UserMembershipsTable_ItemSecurity = "ItemSecurity";

	internal const string UserMembershipsTable_IsExpanded = "IsExpanded";

	internal const long DefaultPollFrequncy = 60L;

	internal const long DefaultRetentionPeriod = 28800L;

	internal const long MaxSeconds = 2147483L;

	private const string SprocStringDelimiter = ";";

	private const string SprocStringEscapeChar = "^";

	private const string SprocStringEscapedDelimiter = "^;";

	private const string SprocStringEscapedEscapeChar = "^;";

	protected const ulong MaxCacheSize = 268435456uL;

	protected const PriorityType Priority = PriorityType.High;

	protected const string SprocBulkValue = "Bulk";

	protected const string SprocKeyColumnValue = "KeyColumn";

	protected const int SprocKeyValueMaxLength = 4000;

	protected const int SprocIndividualValueMaxlength = 400;

	protected const int PartitionIDPrimaryKeyPosition = 0;

	protected const int MainPrimaryKeyPosition = 1;

	protected const string PartitionListLockPrefix = "PartitionList";

	protected const string PROFILE_GetChangedUsers = "profile_GetChangedUsers";

	protected const string GetChanges_OverallMinEventID = "OverallMinEventID";

	protected const string GetChanges_OverallMaxEventID = "OverallMaxEventID";

	protected const string GetChanges_TotalRecordIDs = "TotalRecordIDs";

	protected const string GetChanges_ThisBatchSize = "ThisBatchSize";

	protected const string GetChanges_MaxEventID = "EventID";

	protected const int MaxRowBatchSize = 900;

	internal static Hashtable UserProfileTable_ExtendedPropertyMapping = CreateUserProfileExtendedPropertyMap();

	private object m_ItemCreationCookie;

	protected string m_CacheType;

	protected Guid m_ApplicationId;

	protected List<Guid> m_PartitionIDList;

	protected string m_TableName;

	protected ISPReaderWriterLock m_CacheLock;

	protected ISPReaderWriterLock m_PartitionListLock;

	private Timer m_RetentionPeriodTimerJob;

	private Timer m_ChangePollTimerJob;

	private int m_ChangeThreadsRunning;

	private int m_CacheRefreshThreadsRunning;

	private PriorityType m_Priority;

	protected TimeSpan m_RetentionPeriod;

	protected TimeSpan m_ChangePollInterval;

	protected ConstructorInfo m_CtorDefault;

	protected List<MethodInfo> m_SetMethodListPrimaryKeyParts;

	protected List<MethodInfo> m_SetMethodListSecondaryKeys;

	protected List<MethodInfo> m_SetMethodListNonKeys;

	protected List<MethodInfo> m_SetMethodListExtendedProps;

	protected List<MethodInfo> m_GetMethodListSecondaryKeys;

	protected List<MethodInfo> m_GetMethodListSearchOnlySecondaryKeys;

	protected List<string> m_PrimaryKeyPartColumnNames;

	protected List<string> m_SecondaryKeyColumnNames;

	protected List<string> m_NonKeyColumnNames;

	protected List<string> m_ExtendedPropNames;

	protected List<string> m_SearchOnlySecondaryKeyColumnNames;

	protected List<string> m_AllPropertyNames;

	protected string m_MainPrimaryKeyColumnName;

	private static Hashtable s_DbCacheMap = new Hashtable();

	private static ISPReaderWriterLock s_CacheMapLock = SPReaderWriterLock.Create("ProfileDBCacheService", ULSCat.msoulscat_SPS_UserProfiles, -1, LockRecursionPolicy.SupportsRecursion, 1000);

	object Microsoft.Office.Server.UserProfiles.Cache.IDBCache.ItemCreationCookie => m_ItemCreationCookie;

	string Microsoft.Office.Server.UserProfiles.Cache.IDBCache.CacheType => m_CacheType;

	Guid Microsoft.Office.Server.UserProfiles.Cache.IDBCache.ApplicationId => m_ApplicationId;

	string Microsoft.Office.Server.UserProfiles.Cache.IDBCache.TableName => m_TableName;

	private static Hashtable CreateUserProfileExtendedPropertyMap()
	{
		Hashtable hashtable = new Hashtable();
		hashtable.Add("NTName", "AccountName");
		hashtable.Add("Email", "WorkEmail");
		hashtable.Add("SipAddress", "SPS-SipAddress");
		hashtable.Add("UserID", "UserProfile_GUID");
		return hashtable;
	}

	internal static Microsoft.Office.Server.UserProfiles.Cache.IDBCache GetDBCache(string tableName)
	{
		Microsoft.Office.Server.UserProfiles.Cache.IDBCache iDBCache = null;
		using (s_CacheMapLock.AcquireUpgradableReaderLock())
		{
			iDBCache = (Microsoft.Office.Server.UserProfiles.Cache.IDBCache)s_DbCacheMap[tableName];
			if (iDBCache != null)
			{
				return iDBCache;
			}
			using (s_CacheMapLock.AcquireWriterLock())
			{
				Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = (Microsoft.Office.Server.Administration.UserProfileApplication)SPIisWebServiceApplication.Current;
				if (userProfileApplication != null)
				{
					iDBCache = CreateDBCache(userProfileApplication, tableName, null);
				}
				s_DbCacheMap[tableName] = iDBCache;
				return iDBCache;
			}
		}
	}

	internal static Microsoft.Office.Server.UserProfiles.Cache.IDBCache CreateDBCache(Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication, string tableName, object itemCreationCookie)
	{
		Microsoft.Office.Server.UserProfiles.Cache.DBCache dBCache = null;
		string text;
		if ((text = tableName) != null && text == "UserProfile_Full")
		{
			return new Microsoft.Office.Server.UserProfiles.Cache.UserProfileDBCache(userProfileApplication, itemCreationCookie);
		}
		throw new NotImplementedException();
	}

	protected DBCache(Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication, string tableName, Type itemType, object itemCreationCookie, PriorityType priority, ulong maxCacheSize)
	{
		if (userProfileApplication == null)
		{
			throw new ArgumentNullException("userProfileApplication");
		}
		checked
		{
			m_RetentionPeriod = new TimeSpan(10000000 * userProfileApplication.DbCacheRetentionPeriod);
			m_ChangePollInterval = new TimeSpan(10000000 * userProfileApplication.DbCachePollFrequncy);
			string text = userProfileApplication.Id.ToString() + "." + tableName;
			if (!SPCache.Cache.ObjectCacheExists(text))
			{
				SPCache.Cache.CreateMossObjectCache(text, (byte)priority, m_RetentionPeriod, maxCacheSize);
			}
			m_ItemCreationCookie = itemCreationCookie;
			m_CacheType = text;
			m_ApplicationId = userProfileApplication.Id;
			m_TableName = tableName;
			m_Priority = priority;
			m_PartitionIDList = new List<Guid>();
			try
			{
				ReflectOnItemType(itemType);
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(1668183088u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "DBCache.ReflectOnItemType() Exception: {0}.", ex);
				throw new InvalidOperationException(StringResourceManager.GetString("Exception_UserProfile_cs41"), ex);
			}
			m_CacheLock = SPReaderWriterLock.Create(text, ULSCat.msoulscat_SPS_UserProfiles, -1, LockRecursionPolicy.NoRecursion, 1000);
			m_PartitionListLock = SPReaderWriterLock.Create("PartitionList" + text);
			m_ChangePollTimerJob = new Timer(DBChangePollTimerJob, this, m_ChangePollInterval, m_ChangePollInterval);
			m_RetentionPeriodTimerJob = new Timer(DBRetentionPeriodTimerJob, this, m_RetentionPeriod, m_RetentionPeriod);
		}
	}

	public virtual void Dispose()
	{
		m_ChangePollTimerJob.Dispose();
		m_RetentionPeriodTimerJob.Dispose();
		SPCache.Cache.Clear(m_CacheType);
		SPCache.Cache.ReleaseMossObjectCache(m_CacheType);
	}

	protected abstract bool InitializeNewPartition(Guid partitionID);

	protected bool EnsurePartitionID(Guid partitionID)
	{
		using (m_PartitionListLock.AcquireUpgradableReaderLock())
		{
			if (m_PartitionIDList.Contains(partitionID))
			{
				return true;
			}
			using (m_PartitionListLock.AcquireWriterLock())
			{
				if (!InitializeNewPartition(partitionID))
				{
					return false;
				}
				m_PartitionIDList.Add(partitionID);
			}
		}
		return true;
	}

	internal SqlSession GetProfileDatabaseSqlSession(Guid partitionId, out string schemaName)
	{
		Microsoft.Office.Server.Administration.UserProfileService service = Microsoft.Office.Server.Administration.UserProfileService.Service;
		if (null == service)
		{
			throw new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileService"));
		}
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = service.Applications[m_ApplicationId];
		if (null == userProfileApplication)
		{
			throw new InvalidOperationException(StringResourceManager.GetString("Exception_UserProfileGlobal_ApplicationNotAvailable"));
		}
		SqlSession profileDatabaseSqlSession = userProfileApplication.GetProfileDatabaseSqlSession(partitionId, out schemaName);
		if (profileDatabaseSqlSession == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString("Exception_UserProfile_cs40"));
		}
		return profileDatabaseSqlSession;
	}

	protected static string PKToString(object pk)
	{
		int num = 0;
		try
		{
			if (pk == null)
			{
				return null;
			}
			if (pk.GetType().IsArray)
			{
				object[] array = (object[])pk;
				StringBuilder stringBuilder = new StringBuilder();
				for (num = 0; num < array.Length; num = checked(num + 1))
				{
					stringBuilder.Append(array[num].ToString());
				}
				return stringBuilder.ToString();
			}
			return pk.ToString();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1668183089u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "DBCache.PKToString() Exception: {0}.", ex);
			throw;
		}
	}

	protected static bool GetSafeBool(object objData)
	{
		if (objData == DBNull.Value || objData == null)
		{
			return false;
		}
		if (objData is bool)
		{
			return (bool)objData;
		}
		return (int)objData == 1;
	}

	protected void ReflectOnItemType(Type itemType)
	{
		m_SetMethodListPrimaryKeyParts = new List<MethodInfo>();
		m_SetMethodListSecondaryKeys = new List<MethodInfo>();
		m_SetMethodListNonKeys = new List<MethodInfo>();
		m_SetMethodListExtendedProps = new List<MethodInfo>();
		m_GetMethodListSecondaryKeys = new List<MethodInfo>();
		m_GetMethodListSearchOnlySecondaryKeys = new List<MethodInfo>();
		m_CtorDefault = null;
		m_PrimaryKeyPartColumnNames = new List<string>();
		m_SecondaryKeyColumnNames = new List<string>();
		m_SearchOnlySecondaryKeyColumnNames = new List<string>();
		m_NonKeyColumnNames = new List<string>();
		m_ExtendedPropNames = new List<string>();
		m_AllPropertyNames = new List<string>();
		m_MainPrimaryKeyColumnName = null;
		if (null == itemType)
		{
			throw new ArgumentNullException("itemType");
		}
		ConstructorInfo[] constructors = itemType.GetConstructors(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic);
		if (constructors == null || 0 >= constructors.Length)
		{
			throw new ArgumentException("Could not find any constructors for itemType");
		}
		ConstructorInfo[] array = constructors;
		foreach (ConstructorInfo constructorInfo in array)
		{
			if (!(constructorInfo == null))
			{
				ParameterInfo[] parameters = constructorInfo.GetParameters();
				if (parameters != null && parameters.Length == 0)
				{
					m_CtorDefault = constructorInfo;
					break;
				}
			}
		}
		if (m_CtorDefault == null)
		{
			throw new ArgumentException("Found no parameterless constructors for itemType");
		}
		PropertyInfo[] properties = itemType.GetProperties(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic);
		if (properties == null || 0 >= properties.Length)
		{
			throw new ArgumentException("Found no properties for itemType");
		}
		PropertyInfo[] array2 = properties;
		foreach (PropertyInfo propertyInfo in array2)
		{
			if (propertyInfo == null)
			{
				continue;
			}
			bool bFound = false;
			bool bFound2 = false;
			List<MethodInfo> listPropGetMethodInfo = null;
			if (propertyInfo.CanRead && propertyInfo.CanWrite)
			{
				ReflectOnItemTypePkPart(propertyInfo, ref m_SetMethodListPrimaryKeyParts, ref listPropGetMethodInfo, ref m_PrimaryKeyPartColumnNames, ref m_MainPrimaryKeyColumnName, ref bFound);
				if (!bFound)
				{
					ReflectOnItemTypeOtherParts(propertyInfo, typeof(Microsoft.Office.Server.UserProfiles.Cache.SecondaryKey), ref m_SetMethodListSecondaryKeys, ref m_GetMethodListSecondaryKeys, ref m_SecondaryKeyColumnNames, ref bFound);
				}
				if (!bFound)
				{
					ReflectOnItemTypeOtherParts(propertyInfo, typeof(Microsoft.Office.Server.UserProfiles.Cache.NonKey), ref m_SetMethodListNonKeys, ref listPropGetMethodInfo, ref m_NonKeyColumnNames, ref bFound);
				}
				if (!bFound)
				{
					ReflectOnItemTypeOtherParts(propertyInfo, typeof(Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty), ref m_SetMethodListExtendedProps, ref listPropGetMethodInfo, ref m_ExtendedPropNames, ref bFound2);
				}
			}
			if (propertyInfo.CanRead && !bFound)
			{
				ReflectOnItemTypeOtherParts(propertyInfo, typeof(Microsoft.Office.Server.UserProfiles.Cache.SecondarySearchOnlyKey), ref listPropGetMethodInfo, ref m_GetMethodListSearchOnlySecondaryKeys, ref m_SearchOnlySecondaryKeyColumnNames, ref bFound);
			}
		}
		EnsureAllPropertyNames();
	}

	protected void EnsureAllPropertyNames()
	{
		if (m_TableName == "UserProfile_Full")
		{
			m_AllPropertyNames.AddRange(Microsoft.Office.Server.UserProfiles.Cache.UserProfileDBCache.GetExtendedPropertyNamesFor(m_PrimaryKeyPartColumnNames));
			m_AllPropertyNames.AddRange(Microsoft.Office.Server.UserProfiles.Cache.UserProfileDBCache.GetExtendedPropertyNamesFor(m_SecondaryKeyColumnNames));
			m_AllPropertyNames.AddRange(Microsoft.Office.Server.UserProfiles.Cache.UserProfileDBCache.GetExtendedPropertyNamesFor(m_NonKeyColumnNames));
		}
		else
		{
			m_AllPropertyNames.AddRange(m_PrimaryKeyPartColumnNames);
			m_AllPropertyNames.AddRange(m_SecondaryKeyColumnNames);
			m_AllPropertyNames.AddRange(m_NonKeyColumnNames);
		}
		m_AllPropertyNames.AddRange(m_ExtendedPropNames);
	}

	private static void ReflectOnItemTypePkPart(PropertyInfo propInfo, ref List<MethodInfo> listPropSetMethodInfo, ref List<MethodInfo> listPropGetMethodInfo, ref List<string> primaryKeyPartColumnNames, ref string mainPrimaryKeyColumnName, ref bool bFound)
	{
		ReflectOnItemTypeOtherParts(propInfo, typeof(Microsoft.Office.Server.UserProfiles.Cache.PrimaryKeyPart), ref listPropSetMethodInfo, ref listPropGetMethodInfo, ref primaryKeyPartColumnNames, ref bFound);
		if (!bFound)
		{
			return;
		}
		int num = checked(primaryKeyPartColumnNames.Count - 1);
		switch (num)
		{
		case 0:
			if (primaryKeyPartColumnNames[num] != "PartitionID")
			{
				throw new InvalidOperationException(StringResourceManager.GetString("Exception_UserProfile_cs39"));
			}
			break;
		case 1:
			mainPrimaryKeyColumnName = primaryKeyPartColumnNames[num];
			break;
		default:
			throw new InvalidOperationException(StringResourceManager.GetString("Exception_UserProfile_cs39"));
		}
	}

	private static void ReflectOnItemTypeOtherParts(PropertyInfo propInfo, Type keyType, ref List<MethodInfo> listPropSetMethodInfo, ref List<MethodInfo> listPropGetMethodInfo, ref List<string> keyPartColumnNames, ref bool bFound)
	{
		object[] customAttributes = propInfo.GetCustomAttributes(keyType, inherit: true);
		if (customAttributes == null || 1 != customAttributes.Length)
		{
			return;
		}
		Microsoft.Office.Server.UserProfiles.Cache.KeyBase keyBase = (Microsoft.Office.Server.UserProfiles.Cache.KeyBase)customAttributes[0];
		if (keyBase == null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs42"), new object[1] { "DBCache.ReflectOnItemTypeOtherParts" }));
		}
		if (keyPartColumnNames.Contains(keyBase.columnName))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs43"), new object[1] { "DBCache.ReflectOnItemTypeOtherParts" }));
		}
		keyPartColumnNames.Add(keyBase.columnName);
		if (listPropSetMethodInfo != null)
		{
			MethodInfo setMethod = propInfo.GetSetMethod(nonPublic: true);
			if (setMethod == null)
			{
				setMethod = propInfo.GetSetMethod();
			}
			if (setMethod == null)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs46"), new object[1] { "DBCache.ReflectOnItemTypeOtherParts" }));
			}
			listPropSetMethodInfo.Add(setMethod);
		}
		if (listPropGetMethodInfo != null)
		{
			MethodInfo getMethod = propInfo.GetGetMethod(nonPublic: true);
			if (getMethod == null)
			{
				getMethod = propInfo.GetGetMethod();
			}
			if (getMethod == null)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs47"), new object[1] { "DBCache.ReflectOnItemTypeOtherParts" }));
			}
			listPropGetMethodInfo.Add(getMethod);
		}
		bFound = true;
	}

	protected static DateTime GetCurrentSystemTime()
	{
		return new DateTime(DateTime.UtcNow.Ticks);
	}

	protected object GetPrimaryKeyFromSqlRecord(SqlDataReader sqlRecord)
	{
		object[] array = null;
		int num = 0;
		if (sqlRecord == null)
		{
			throw new ArgumentNullException("sqlRecord");
		}
		if (m_PrimaryKeyPartColumnNames == null || 0 >= m_PrimaryKeyPartColumnNames.Count)
		{
			throw new ArgumentException("m_PrimaryKeyPartColumnNames");
		}
		try
		{
			array = new object[m_PrimaryKeyPartColumnNames.Count];
			for (num = 0; num < m_PrimaryKeyPartColumnNames.Count; num = checked(num + 1))
			{
				array[num] = sqlRecord[m_PrimaryKeyPartColumnNames[num]];
				if (array[num] == null)
				{
					return null;
				}
			}
			return array;
		}
		catch
		{
			throw;
		}
	}

	protected Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem FillDBItemFromSqlRecord(SqlDataReader sqlRecord)
	{
		int num = 0;
		checked
		{
			try
			{
				if (sqlRecord == null)
				{
					throw new ArgumentNullException("sqlRecord");
				}
				Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem iDBCacheItem = (Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem)m_CtorDefault.Invoke(null);
				if (iDBCacheItem == null)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs44"), new object[1] { m_CtorDefault.Name }));
				}
				iDBCacheItem.InitializeAfterEmptyCreate(this);
				for (num = 0; num < m_PrimaryKeyPartColumnNames.Count; num++)
				{
					object obj = sqlRecord[m_PrimaryKeyPartColumnNames[num]];
					if (obj == null || obj == DBNull.Value)
					{
						throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs45"), new object[1] { GetType() }));
					}
					if (m_SetMethodListPrimaryKeyParts[num] != null)
					{
						m_SetMethodListPrimaryKeyParts[num].Invoke(iDBCacheItem, new object[1] { obj });
					}
				}
				for (num = 0; num < m_SecondaryKeyColumnNames.Count; num++)
				{
					object obj2 = sqlRecord[m_SecondaryKeyColumnNames[num]];
					if (obj2 != null && obj2 != DBNull.Value && m_SetMethodListSecondaryKeys[num] != null)
					{
						m_SetMethodListSecondaryKeys[num].Invoke(iDBCacheItem, new object[1] { obj2 });
					}
				}
				for (num = 0; num < m_NonKeyColumnNames.Count; num++)
				{
					object obj3 = sqlRecord[m_NonKeyColumnNames[num]];
					if (obj3 != null && obj3 != DBNull.Value && m_SetMethodListNonKeys[num] != null)
					{
						m_SetMethodListNonKeys[num].Invoke(iDBCacheItem, new object[1] { obj3 });
					}
				}
				return iDBCacheItem;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1668183090u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}::GetDBItemFromSqlRecord(): {1}.", GetType(), ex);
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs45"), new object[1] { GetType() }), ex);
			}
		}
	}

	protected abstract bool IsBulkGetSupported(string columnName);

	protected abstract void GetBulkDBItemsByKey(string columnName, Guid partitionID, Hashtable keyValueToIndexMap, string strKeyValues, ref List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> itemsList);

	protected abstract Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem GetDBItemByKey(string keyName, Guid partitionID, object keyValue);

	protected List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> GetBulkDBItemsByKeyWrapper(string keyName, Guid partitionID, Hashtable keyValueToIndexMap)
	{
		if (string.IsNullOrEmpty(keyName))
		{
			throw new ArgumentNullException("keyName");
		}
		if (keyValueToIndexMap == null || keyValueToIndexMap.Count == 0)
		{
			throw new ArgumentNullException("keyValueToIndexMap");
		}
		if (!IsBulkGetSupported(keyName))
		{
			throw new InvalidOperationException(StringResourceManager.GetString("Exception_UserProfile_cs39"));
		}
		List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> itemsList = new List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem>(keyValueToIndexMap.Count);
		StringBuilder stringBuilder = new StringBuilder();
		List<string> list = new List<string>();
		foreach (object key in keyValueToIndexMap.Keys)
		{
			itemsList.Add(null);
			if (key == null)
			{
				continue;
			}
			string text = key.ToString();
			if (text.Length > 400)
			{
				ULS.SendTraceTag(1681220977u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}::GetDBItemsFromSecondaryKey(): Input string too long to be parsed by SQL.", GetType());
				continue;
			}
			text = text.Replace(";", "^;");
			text = text.Replace("^", "^;");
			if (4000 <= checked(text.Length + stringBuilder.Length))
			{
				list.Add(stringBuilder.ToString());
				stringBuilder = new StringBuilder();
			}
			else if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(";");
			}
			stringBuilder.Append(text);
		}
		list.Add(stringBuilder.ToString());
		foreach (string item in list)
		{
			if (!string.IsNullOrEmpty(item))
			{
				GetBulkDBItemsByKey(keyName, partitionID, keyValueToIndexMap, item, ref itemsList);
			}
		}
		return itemsList;
	}

	public virtual List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> GetBulk(Microsoft.Office.Server.UserProfiles.Cache.IDBCacheSearchCriteria searchCriteria, IList keyValues)
	{
		if (searchCriteria == null || string.IsNullOrEmpty(searchCriteria.SearchColumn))
		{
			throw new ArgumentNullException("searchCriteria");
		}
		if (keyValues == null || keyValues.Count == 0)
		{
			throw new ArgumentNullException("keyValues");
		}
		Hashtable hashtable = new Hashtable();
		List<int> list = new List<int>();
		List<int> list2 = new List<int>();
		List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> itemList = new List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem>();
		int num = 0;
		int num2 = 0;
		if (!EnsurePartitionID(searchCriteria.PartitionID))
		{
			ULS.SendTraceTag(5904334u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "DBCache.GetBulk: searchCriteria's partition [Id={0}] not found.", searchCriteria.PartitionID);
			return itemList;
		}
		checked
		{
			foreach (object keyValue in keyValues)
			{
				string text = null;
				if (keyValue != null)
				{
					text = (keyValue.GetType().IsArray ? ArrayToKeyValue(keyValue) : keyValue.ToString());
				}
				if (keyValue == null || string.IsNullOrEmpty(text))
				{
					itemList.Add(null);
					num++;
					continue;
				}
				Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem iDBCacheItem = DoCacheLookup(searchCriteria.SearchColumn, searchCriteria.PartitionID, text);
				itemList.Add(iDBCacheItem);
				if (iDBCacheItem == null)
				{
					object key = ((keyValue is string) ? text.ToUpperInvariant() : keyValue);
					if (!hashtable.ContainsKey(key))
					{
						hashtable.Add(key, num2);
						list.Add(num);
						num2++;
					}
					else
					{
						list2.Add(num);
					}
				}
				else
				{
					ULS.SendTraceTag(1668183344u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}: PartitionId: {1}. Retrieved record from cache for search key {2}", GetType().Name, searchCriteria.PartitionID, searchCriteria.SearchColumn);
				}
				num++;
			}
			if (hashtable.Count > 0)
			{
				DoDatabaseLookup(hashtable, list, searchCriteria.SearchColumn, searchCriteria.PartitionID, ref itemList);
				if (list2.Count > 0)
				{
					foreach (int item in list2)
					{
						itemList[item] = DoCacheLookup(searchCriteria.SearchColumn, searchCriteria.PartitionID, keyValues[item].ToString());
					}
				}
			}
			if (itemList[0] == null)
			{
				ULS.SendTraceTag(5845596u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "DBCache.GetBulk: returning null");
			}
			else
			{
				ULS.SendTraceTag(5845597u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "DBCache.GetBulk: returning PersonalSpace={0}, FeedIdentifier={1}", ((Microsoft.Office.Server.UserProfiles.Cache.UserData)itemList[0]).PersonalSpace, ((Microsoft.Office.Server.UserProfiles.Cache.UserData)itemList[0]).FeedIdentifier);
			}
			return itemList;
		}
	}

	public virtual Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem Get(Microsoft.Office.Server.UserProfiles.Cache.IDBCacheSearchCriteria searchCriteria, object primaryKey)
	{
		if (primaryKey == null)
		{
			throw new ArgumentNullException("primaryKey");
		}
		if (!primaryKey.GetType().IsArray || ((object[])primaryKey).Length != m_PrimaryKeyPartColumnNames.Count)
		{
			throw new ArgumentException("PrimaryKey must be an object[] array of size " + m_PrimaryKeyPartColumnNames.Count);
		}
		if (searchCriteria.SearchColumn != m_MainPrimaryKeyColumnName)
		{
			throw new ArgumentException(null, "searchCriteria");
		}
		if (!EnsurePartitionID(searchCriteria.PartitionID))
		{
			ULS.SendTraceTag(5904335u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "DBCache.Get: searchCriteria's partition [Id={0}] not found.", searchCriteria.PartitionID);
			return null;
		}
		List<object> keyValues = new List<object>();
		List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> list = null;
		list = ((Microsoft.Office.Server.UserProfiles.Cache.IDBCache)this).GetBulk(searchCriteria, (IList)keyValues);
		if (list == null || list.Count < 1)
		{
			return null;
		}
		return list[0];
	}

	public virtual List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> GetByIndex(Microsoft.Office.Server.UserProfiles.Cache.IDBCacheSearchCriteria searchCriteria, object keyValue)
	{
		if (searchCriteria == null || string.IsNullOrEmpty(searchCriteria.SearchColumn))
		{
			throw new ArgumentNullException("searchCriteria");
		}
		if (keyValue == null)
		{
			throw new ArgumentNullException("keyValue");
		}
		if (!m_SecondaryKeyColumnNames.Contains(searchCriteria.SearchColumn) && !m_SearchOnlySecondaryKeyColumnNames.Contains(searchCriteria.SearchColumn))
		{
			throw new ArgumentException(null, "searchCriteria");
		}
		EnsurePartitionID(searchCriteria.PartitionID);
		List<object> list = new List<object>();
		List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> list2 = null;
		list.Add(keyValue);
		return ((Microsoft.Office.Server.UserProfiles.Cache.IDBCache)this).GetBulk(searchCriteria, (IList)list);
	}

	protected void Put(Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem item)
	{
		if (item == null)
		{
			return;
		}
		string id = PKToString(item.PrimaryKey);
		List<KeyValuePair> keyValuePairs = GetKeyValuePairs(item);
		using (m_CacheLock.AcquireWriterLock())
		{
			SPCachedObject cacheObject = new SPCachedObject(id, item, keyValuePairs, m_RetentionPeriod);
			SPCache.Cache.Put(m_CacheType, cacheObject);
		}
	}

	internal static string ArrayToKeyValue(object obj)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (obj == null || !obj.GetType().IsArray)
		{
			return string.Empty;
		}
		Type elementType = obj.GetType().GetElementType();
		IEnumerable enumerable = null;
		if (elementType.Equals(typeof(byte)))
		{
			enumerable = (byte[])obj;
		}
		else if (elementType.Equals(typeof(int)))
		{
			enumerable = (int[])obj;
		}
		else if (elementType.Equals(typeof(long)))
		{
			enumerable = (long[])obj;
		}
		else if (elementType.Equals(typeof(Guid)))
		{
			enumerable = (Guid[])obj;
		}
		foreach (object item in enumerable)
		{
			stringBuilder.Append(item.ToString());
			stringBuilder.Append("-");
		}
		return stringBuilder.ToString();
	}

	protected virtual List<KeyValuePair> GetKeyValuePairs(Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem item)
	{
		List<KeyValuePair> list = null;
		int num = 0;
		if (item == null)
		{
			return null;
		}
		checked
		{
			try
			{
				if (m_SecondaryKeyColumnNames != null && m_SecondaryKeyColumnNames.Count >= 1)
				{
					list = new List<KeyValuePair>();
					for (num = 0; num < m_SecondaryKeyColumnNames.Count; num++)
					{
						if (!(m_GetMethodListSecondaryKeys[num] == null))
						{
							object obj = m_GetMethodListSecondaryKeys[num].Invoke(item, null);
							string empty = string.Empty;
							if (obj != null)
							{
								empty = string.Concat(str1: (!obj.GetType().IsArray) ? obj.ToString().ToUpperInvariant() : ArrayToKeyValue(obj), str0: item.PartitionID.ToString());
								KeyValuePair item2 = new KeyValuePair(m_SecondaryKeyColumnNames[num], empty);
								list.Add(item2);
							}
						}
					}
				}
				if (m_SearchOnlySecondaryKeyColumnNames != null && m_SearchOnlySecondaryKeyColumnNames.Count >= 1)
				{
					if (list == null)
					{
						list = new List<KeyValuePair>();
					}
					for (num = 0; num < m_SearchOnlySecondaryKeyColumnNames.Count; num++)
					{
						if (!(m_GetMethodListSearchOnlySecondaryKeys[num] == null))
						{
							object obj2 = m_GetMethodListSearchOnlySecondaryKeys[num].Invoke(item, null);
							string empty2 = string.Empty;
							if (obj2 != null)
							{
								empty2 = string.Concat(str1: (!obj2.GetType().IsArray) ? obj2.ToString().ToUpperInvariant() : ArrayToKeyValue(obj2), str0: item.PartitionID.ToString());
								KeyValuePair item3 = new KeyValuePair(m_SearchOnlySecondaryKeyColumnNames[num], empty2);
								list.Add(item3);
							}
						}
					}
				}
				return list;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1668183351u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ProfileDBCacheService.GetUserData() Unexpected Exception: {0}", ex);
				throw;
			}
		}
	}

	protected void DoDatabaseLookup(Hashtable keyIndexMap, List<int> keyIndexes, string searchColumn, Guid partitionID, ref List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> itemList)
	{
		List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> list = null;
		checked
		{
			if (IsBulkGetSupported(searchColumn))
			{
				list = GetBulkDBItemsByKeyWrapper(searchColumn, partitionID, keyIndexMap);
			}
			else
			{
				list = new List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem>(keyIndexMap.Keys.Count);
				for (int i = 0; i < keyIndexMap.Keys.Count; i++)
				{
					list.Add(null);
				}
				foreach (object key in keyIndexMap.Keys)
				{
					Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem dBItemByKey = GetDBItemByKey(searchColumn, partitionID, key);
					int index = (int)keyIndexMap[key];
					list[index] = dBItemByKey;
				}
			}
			if (list == null)
			{
				throw new InvalidOperationException();
			}
			int num = 0;
			foreach (Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem item in list)
			{
				if (item != null)
				{
					Put(item);
				}
				itemList[keyIndexes[num]] = item;
				num++;
			}
		}
	}

	protected virtual Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem DoCacheLookup(string searchColumn, Guid partitionID, string keyValueString)
	{
		Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem result = null;
		if (searchColumn == m_MainPrimaryKeyColumnName)
		{
			object pk = new object[2] { partitionID, keyValueString };
			string id = PKToString(pk);
			result = (Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem)SPCache.Cache.Get(m_CacheType, id);
		}
		else
		{
			List<SPCachedObject> list = null;
			string value = partitionID.ToString() + keyValueString.ToUpperInvariant();
			list = SPCache.Cache.GetByIndex(m_CacheType, searchColumn, value);
			if (list != null && list.Count > 0)
			{
				result = (Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem)list[0].Data;
			}
		}
		return result;
	}

	private static void DBChangePollTimerJob(object state)
	{
		Microsoft.Office.Server.UserProfiles.Cache.DBCache dBCache = null;
		try
		{
			dBCache = state as Microsoft.Office.Server.UserProfiles.Cache.DBCache;
			dBCache.DBLookForChangesSafe();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1681220978u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}.DBChangePollTimerJob() Exception: {1}.", dBCache.GetType(), ex);
		}
	}

	private void DBLookForChangesSafe()
	{
		try
		{
			Interlocked.Increment(ref m_ChangeThreadsRunning);
			if (m_ChangeThreadsRunning <= 1)
			{
				DBLookForChanges();
			}
		}
		finally
		{
			Interlocked.Decrement(ref m_ChangeThreadsRunning);
		}
	}

	protected abstract void DBLookForChanges();

	private static void DBRetentionPeriodTimerJob(object state)
	{
		Microsoft.Office.Server.UserProfiles.Cache.DBCache dBCache = null;
		try
		{
			dBCache = state as Microsoft.Office.Server.UserProfiles.Cache.DBCache;
			dBCache.DBRefreshCacheSafe();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1681220979u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}.DBRetentionPeriodTimerJob() Exception: {1}.", dBCache.GetType(), ex);
		}
	}

	private void DBRefreshCacheSafe()
	{
		try
		{
			Interlocked.Increment(ref m_CacheRefreshThreadsRunning);
			if (m_CacheRefreshThreadsRunning <= 1)
			{
				DBRefreshCache();
			}
		}
		finally
		{
			Interlocked.Decrement(ref m_CacheRefreshThreadsRunning);
		}
	}

	protected abstract void DBRefreshCache();
}

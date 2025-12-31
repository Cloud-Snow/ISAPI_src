using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal class SPWebApplicationMigrator : IDisposable
{
	private class SPCommonMigrateUserLogData
	{
		public int ContentDatabaseCount;

		public int SPSiteCount;

		public int UserNotInSourceFormatCount;

		public int UserAlreadyMigrated;

		public int UserUnhandledCount;

		public int UserSucceededCount;

		public int UserFailedCount;

		public int UserPendingCount;

		public int UserSkipped;

		public int UserIgnoredCount;
	}

	private SPWebApplication m_WebApplication;

	private SPContentDatabase m_ContentDatabase;

	private SPSite m_Site;

	private SPList m_UserInfoList;

	private string m_UserInfoListLoginColumnName;

	private string m_UserInfoListDeleteColumnName;

	private SPWebApplication.IMigrateUserCallback m_MigrateUserCallback;

	private IMigrateEntityForWebApplicationCallback m_MigrateEntityCallback;

	private SqlCommand m_SqlBatch;

	private int m_SqlBatchCommandTextThreshhold = 65000;

	private int m_SqlBatchParamCountThreshhold = 1000;

	private SPCommonMigrateUserLogData m_LoggingData;

	private Dictionary<string, SPMigrationRecord> m_MigrationCache;

	private SPMigrateEntitiesOperationParameters m_MigrationInputParameters;

	private SPPolicy m_Policy;

	private SPPolicyRole m_PolicyRole;

	private StreamWriter m_UserDataLogFile;

	private Dictionary<string, SPMigrationRecord> MigrationCache
	{
		get
		{
			Dictionary<string, SPMigrationRecord> dictionary = null;
			if (!(m_MigrateEntityCallback is SPClaimsMigration { KeyMigrationCache: var keyMigrationCache }))
			{
				return m_MigrationCache;
			}
			return keyMigrationCache;
		}
	}

	private SPWebApplicationMigrator(SPWebApplication application, SPMigrateEntitiesOperationParameters parameters)
	{
		if (null == application)
		{
			ULS.SendTraceTag(6943759u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The application is null.");
			throw new ArgumentNullException("application");
		}
		m_WebApplication = application;
		m_Site = null;
		m_UserInfoList = null;
		m_UserInfoListLoginColumnName = null;
		m_UserInfoListDeleteColumnName = null;
		m_MigrateUserCallback = null;
		m_MigrateEntityCallback = null;
		m_SqlBatch = null;
		m_LoggingData = new SPCommonMigrateUserLogData();
		m_MigrationCache = new Dictionary<string, SPMigrationRecord>();
		if (parameters != null)
		{
			m_MigrationInputParameters = parameters;
		}
	}

	public SPWebApplicationMigrator(SPWebApplication application, SPMigrateEntitiesOperationParameters parameters, SPWebApplication.IMigrateUserCallback callback)
		: this(application, parameters)
	{
		m_MigrateUserCallback = callback;
		m_MigrateEntityCallback = null;
	}

	public SPWebApplicationMigrator(SPWebApplication application, SPMigrateEntitiesOperationParameters parameters, IMigrateEntityForWebApplicationCallback callback)
		: this(application, parameters)
	{
		m_MigrateUserCallback = null;
		m_MigrateEntityCallback = callback;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		if (m_SqlBatch != null)
		{
			ULS.SendTraceTag(5325726u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Had to dispose of a SQL statement. This shouldn't happen and means there are probably unmigrated accounts...");
			m_SqlBatch.Dispose();
			m_SqlBatch = null;
		}
	}

	private string LogPrefix()
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (null != m_WebApplication)
		{
			stringBuilder.AppendFormat("SPWebApplication '{0}'", m_WebApplication.Id);
		}
		if (null != m_ContentDatabase)
		{
			stringBuilder.AppendFormat(", SPContentDatabase '{0}'", m_ContentDatabase.Id);
		}
		if (m_Site != null)
		{
			stringBuilder.AppendFormat(", SPSite '{0}'", m_Site.ID);
		}
		return stringBuilder.ToString();
	}

	private string LogPrefix(string zoneName, SPPolicy policy)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (null != m_WebApplication)
		{
			stringBuilder.AppendFormat("SPWebApplication '{0}'", m_WebApplication.Id);
		}
		if (!string.IsNullOrEmpty(zoneName))
		{
			stringBuilder.AppendFormat(",  SPUrlZone '{0}'", zoneName);
		}
		if (policy != null)
		{
			stringBuilder.AppendFormat(", SPPolicy '{0}'", policy.Id);
		}
		return stringBuilder.ToString();
	}

	internal bool CurrentUserCanMigrateUsers()
	{
		foreach (SPContentDatabase contentDatabase in m_WebApplication.ContentDatabases)
		{
			ULS.SendTraceTag(5325727u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "{0}: Checking access to database {1}", LogPrefix(), contentDatabase.Name);
			if (!SPDatabase.IsCurrentUserSqlSecurityAdmin(contentDatabase.SqlSession))
			{
				ULS.SendTraceTag(5325728u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Current user has no access to database {1}", LogPrefix(), contentDatabase.Name);
				return false;
			}
		}
		ULS.SendTraceTag(5325729u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "{0}: Current user has access to all databases", LogPrefix());
		return true;
	}

	private void BuildSqlRequestForEntity(SPMigrationEntity entity)
	{
		if (entity == null)
		{
			ULS.SendTraceTag(6943760u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		if (!entity.IsReadyToMigrate)
		{
			ULS.SendTraceTag(6943761u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is not ready to migrate.");
			throw new ArgumentException(null, "entity");
		}
		if (m_SqlBatch == null)
		{
			m_SqlBatch = new SqlCommand();
		}
		string text = m_SqlBatch.CommandText.Length.ToString(CultureInfo.InvariantCulture);
		SqlCommand sqlBatch = m_SqlBatch;
		sqlBatch.CommandText = sqlBatch.CommandText + "exec proc_SecMigrateUser @siteID" + text;
		m_SqlBatch.Parameters.AddWithValue("@siteID" + text, m_Site.ID);
		SqlCommand sqlBatch2 = m_SqlBatch;
		sqlBatch2.CommandText = sqlBatch2.CommandText + ", @oldLogin" + text;
		m_SqlBatch.Parameters.AddWithValue("@oldLogin" + text, entity.Name);
		SqlCommand sqlBatch3 = m_SqlBatch;
		sqlBatch3.CommandText = sqlBatch3.CommandText + ", @newLogin" + text;
		m_SqlBatch.Parameters.AddWithValue("@newLogin" + text, entity.MigratedName);
		SqlCommand sqlBatch4 = m_SqlBatch;
		sqlBatch4.CommandText = sqlBatch4.CommandText + ", @newSid" + text;
		m_SqlBatch.Parameters.AddWithValue("@newSid" + text, entity.MigratedKeyBytes);
		SqlCommand sqlBatch5 = m_SqlBatch;
		sqlBatch5.CommandText = sqlBatch5.CommandText + ", @isWindowsAuth" + text;
		m_SqlBatch.Parameters.AddWithValue("@isWindowsAuth" + text, SPUtility.IsWindowsAuthenticationModeLoginName(entity.MigratedName));
		SqlCommand sqlBatch6 = m_SqlBatch;
		sqlBatch6.CommandText = sqlBatch6.CommandText + ", @userinfoID" + text;
		m_SqlBatch.Parameters.AddWithValue("@userinfoID" + text, m_UserInfoList.ID);
		SqlCommand sqlBatch7 = m_SqlBatch;
		sqlBatch7.CommandText = sqlBatch7.CommandText + ", @loginColName" + text;
		m_SqlBatch.Parameters.AddWithValue("@loginColName" + text, m_UserInfoListLoginColumnName);
		SqlCommand sqlBatch8 = m_SqlBatch;
		sqlBatch8.CommandText = sqlBatch8.CommandText + ", @deletedColName" + text;
		m_SqlBatch.Parameters.AddWithValue("@deletedColName" + text, m_UserInfoListDeleteColumnName);
		m_SqlBatch.CommandText += ";\n";
	}

	private bool ExecuteSqlRequest()
	{
		bool result = false;
		try
		{
			ULS.SendTraceTag(5325730u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "{0}: Executing SQL update query.", LogPrefix());
			m_Site.ContentDatabase.SqlSession.ExecuteNonQuery(m_SqlBatch);
			m_LoggingData.UserSucceededCount += m_LoggingData.UserPendingCount;
			m_LoggingData.UserPendingCount = 0;
			ULS.SendTraceTag(5325731u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "{0}: Successfully executed SQL update query.", LogPrefix());
			result = true;
		}
		catch (Exception ex)
		{
			string text = SPUtility.ExceptionTraceString(ex, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected);
			ULS.SendTraceTag(5325760u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Execution of SQL update query failed. Exception: '{1}' at '{2}'.", LogPrefix(), ex, text);
			m_LoggingData.UserFailedCount += m_LoggingData.UserPendingCount;
			m_LoggingData.UserPendingCount = 0;
			result = false;
		}
		finally
		{
			m_SqlBatch.Dispose();
			m_SqlBatch = new SqlCommand();
		}
		return result;
	}

	private bool ExecuteSqlRequestIfNeeded()
	{
		bool result = false;
		bool flag = false;
		if (m_SqlBatch == null)
		{
			ULS.SendTraceTag(5325761u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Missing SQL update query.", LogPrefix());
			result = false;
		}
		else if (!string.IsNullOrEmpty(m_SqlBatch.CommandText) && m_SqlBatchCommandTextThreshhold < m_SqlBatch.CommandText.Length)
		{
			ULS.SendTraceTag(5325762u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Verbose, "{0}: Executing SQL update query early because its command text is now length '{1}'.", LogPrefix(), m_SqlBatch.CommandText.Length);
			flag = true;
		}
		else if (m_SqlBatchParamCountThreshhold < m_SqlBatch.Parameters.Count)
		{
			ULS.SendTraceTag(5325763u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Verbose, "{0}: Executing SQL update query early because its parameter count is now '{1}'.", LogPrefix(), m_SqlBatch.Parameters.Count);
			flag = true;
		}
		else
		{
			ULS.SendTraceTag(5325764u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Verbose, "{0}: No need to execure the SQL update query.", LogPrefix());
			result = true;
		}
		if (flag)
		{
			result = ExecuteSqlRequest();
		}
		return result;
	}

	private IEnumerable<SPContentDatabase> GetMigrateContentDatabases()
	{
		if (m_MigrationInputParameters != null && m_MigrationInputParameters.MigrateSites && !m_MigrationInputParameters.MigrateAllDatabases)
		{
			ULS.SendTraceTag(5325765u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Migrating configured set of the content databases.", LogPrefix());
			{
				foreach (SPContentDatabase database in m_MigrationInputParameters.DatabasesSubsetToMigrate)
				{
					if (null == database.WebApplication)
					{
						ULS.SendTraceTag(5325766u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Content database '{1}' is not attatched to SPWebApplication so skipping it.", LogPrefix(), database.Id);
					}
					else if (database.WebApplication.Id != m_WebApplication.Id)
					{
						ULS.SendTraceTag(5325767u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Content database '{1}' belongs  to different SPWebApplication '{2}' so skipping it.", LogPrefix(), database.Id, database.WebApplication.Id);
					}
					else
					{
						yield return database;
					}
				}
				yield break;
			}
		}
		if (m_MigrationInputParameters == null || (m_MigrationInputParameters.MigrateSites && m_MigrationInputParameters.MigrateAllDatabases))
		{
			ULS.SendTraceTag(5325768u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Migrating all the content databases.", LogPrefix());
			{
				foreach (SPContentDatabase contentDatabase in m_WebApplication.ContentDatabases)
				{
					yield return contentDatabase;
				}
				yield break;
			}
		}
		yield return null;
	}

	private void CacheEntityMigrationData(SPMigrationEntity entity)
	{
		if (entity == null)
		{
			ULS.SendTraceTag(6943762u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		SPMigrationRecord sPMigrationRecord = null;
		if (!entity.IsReadyToMigrate)
		{
			ULS.SendTraceTag(5325769u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Trying to cache data for entity that is not ready to migrate. {1}", LogPrefix(), entity.LogString());
		}
		else if (!entity.IncludesKey)
		{
			ULS.SendTraceTag(5325770u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Trying to cache data for entity that is not ready to migrate. {1}", LogPrefix(), entity.LogString());
		}
		else if (!MigrationCache.ContainsKey(entity.Key))
		{
			ULS.SendTraceTag(5325771u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "{0}: Caching entity data. {1}", LogPrefix(), entity.LogString());
			sPMigrationRecord = new SPMigrationRecord(entity);
			MigrationCache.Add(entity.Key, sPMigrationRecord);
		}
		else if ((sPMigrationRecord = MigrationCache[entity.Key]) == null)
		{
			ULS.SendTraceTag(5325772u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "{0}: Caching entity data. {1}", LogPrefix(), entity.LogString());
			sPMigrationRecord = new SPMigrationRecord(entity);
			MigrationCache[entity.Key] = sPMigrationRecord;
		}
		else
		{
			ULS.SendTraceTag(5325773u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "{0}: Entity is already cached so no operation. {1}", LogPrefix(), entity.LogString());
		}
	}

	private bool GetEntityMigrationDataFromCache(string entityKey, out SPMigrationRecord data)
	{
		bool result = false;
		data = null;
		if (string.IsNullOrEmpty(entityKey))
		{
			ULS.SendTraceTag(5325774u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Entity key is missing.", LogPrefix());
		}
		else if (MigrationCache == null)
		{
			ULS.SendTraceTag(5325775u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Missing cache data.", LogPrefix());
		}
		else if (MigrationCache.Count == 0)
		{
			ULS.SendTraceTag(5325776u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "{0}: No cache data. Key: {1}", LogPrefix(), entityKey);
		}
		else if (!MigrationCache.ContainsKey(entityKey))
		{
			ULS.SendTraceTag(5325777u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "{0}: No cache data for key. Key: {1}", LogPrefix(), entityKey);
		}
		else if ((data = MigrationCache[entityKey]) == null)
		{
			ULS.SendTraceTag(5325778u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Null data cached. Key: {1}", LogPrefix(), entityKey);
		}
		else if (!data.IncludesKey)
		{
			ULS.SendTraceTag(5325779u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Cached data does not have key information. Key: {1}", LogPrefix(), entityKey);
			data = null;
		}
		else
		{
			ULS.SendTraceTag(5325780u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "{0}: Found cache data. Key: {1}", LogPrefix(), entityKey);
			result = true;
		}
		return result;
	}

	private bool GetEntityMigrationDataFromCache(SPMigrationEntity entity)
	{
		if (entity == null)
		{
			ULS.SendTraceTag(6943763u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		bool flag = false;
		SPMigrationRecord data = null;
		flag = GetEntityMigrationDataFromCache(entity.Key, out data);
		if (flag)
		{
			entity.MigratedName = data.MigratedName;
			entity.MigratedKey = data.MigratedKey;
			ULS.SendTraceTag(5325781u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "{0}: Found cache data. {1}", LogPrefix(), entity.LogString());
		}
		return flag;
	}

	private SPMigrateEntityCallbackResult GetEntityMigrationDataFromNewCallback(SPClaimMigrationContext context, SPMigrationEntity entity)
	{
		if (context == null)
		{
			ULS.SendTraceTag(6943764u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context is null.");
			throw new ArgumentNullException("context");
		}
		if (entity == null)
		{
			ULS.SendTraceTag(6943765u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		SPMigrateEntityCallbackResult sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Failure;
		try
		{
			ULS.SendTraceTag(5325782u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "{0}: Calling convert entity. {1}", LogPrefix(), entity.LogString());
			sPMigrateEntityCallbackResult = m_MigrateEntityCallback.ConvertEntity(context, entity);
			ULS.SendTraceTag(5325783u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "{0}: Called convert entity without exception. {1}", LogPrefix(), entity.LogString());
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5325784u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Exception getting migration data for entity. {1}, Exception: '{2}'.", LogPrefix(), entity.LogString(), ex);
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Failure;
		}
		return sPMigrateEntityCallbackResult;
	}

	private SPMigrateEntityCallbackResult GetEntityMigrationDataFromOldCallback(SPMigrationEntity entity)
	{
		if (entity == null)
		{
			ULS.SendTraceTag(6943766u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		SPMigrateEntityCallbackResult result = SPMigrateEntityCallbackResult.Failure;
		string oldUser = entity.Key;
		string text = null;
		if (entity.AuthenticationType == SPWebApplication.AuthenticationMethod.Windows)
		{
			if (string.IsNullOrEmpty(entity.Key))
			{
				ULS.ShipAssertTag(5325785u, ULSCat.msoulscat_WSS_Migrate, SPWebApplication.AuthenticationMethod.Forms == entity.AuthenticationType || SPWebApplication.AuthenticationMethod.Claims == entity.AuthenticationType, "Windows authentication should return a SID.");
			}
		}
		else if (SPWebApplication.AuthenticationMethod.Forms == entity.AuthenticationType || SPWebApplication.AuthenticationMethod.Claims == entity.AuthenticationType)
		{
			oldUser = entity.Name;
		}
		try
		{
			ULS.SendTraceTag(5325786u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "{0}: Calling convert from old user. {1}", LogPrefix(), entity.LogString());
			text = m_MigrateUserCallback.ConvertFromOldUser(oldUser, entity.AuthenticationType, entity.IsGroup);
			ULS.SendTraceTag(5325787u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "{0}: Calling convert from old user without exception. {1}", LogPrefix(), entity.LogString());
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5325788u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Exception getting migration data for user. {1} Exception: '{2}'", LogPrefix(), entity.LogString(), ex);
			text = null;
		}
		if (text != null && string.Equals("skipUser", text, StringComparison.OrdinalIgnoreCase))
		{
			result = SPMigrateEntityCallbackResult.AlreadyMigrated;
		}
		else if (string.IsNullOrEmpty(text))
		{
			ULS.SendTraceTag(5325789u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Could not get migration data for user. Check migrator for further logs. {1}", LogPrefix(), entity.LogString());
			result = SPMigrateEntityCallbackResult.Failure;
		}
		else
		{
			entity.MigratedName = text;
			if (string.IsNullOrEmpty(entity.MigratedKey))
			{
				ULS.SendTraceTag(5325790u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Could not get migration key for user. {1}", LogPrefix(), entity.LogString());
			}
			else
			{
				result = SPMigrateEntityCallbackResult.Success;
			}
		}
		return result;
	}

	private SPMigrateEntityCallbackResult MigrateEntity(SPMigrationEntity entity)
	{
		SPClaimMigrationContext context = new SPClaimMigrationContext(m_WebApplication);
		return MigrateEntity(context, entity);
	}

	private SPMigrateEntityCallbackResult MigrateEntity(SPClaimMigrationContext context, SPMigrationEntity entity)
	{
		if (context == null)
		{
			ULS.SendTraceTag(6943767u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context is null.");
			throw new ArgumentNullException("context");
		}
		if (null == context.WebApplication)
		{
			ULS.SendTraceTag(6943768u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context's WebApplication property is null.");
			throw new ArgumentException(null, "context");
		}
		if (context.WebApplication.Id != m_WebApplication.Id)
		{
			ULS.SendTraceTag(6943769u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context's WebApplication property does not match this web applicaiton. Context WebApplication: '{0}', Initialized WebApplication: '{1}'.", context.WebApplication.Id, m_WebApplication.Id);
			throw new ArgumentException(null, "context");
		}
		if (entity == null)
		{
			ULS.SendTraceTag(6943770u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		SPMigrateEntityCallbackResult sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Failure;
		bool flag = false;
		if (GetEntityMigrationDataFromCache(entity))
		{
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Success;
			flag = true;
		}
		else if (m_MigrateUserCallback != null)
		{
			sPMigrateEntityCallbackResult = GetEntityMigrationDataFromOldCallback(entity);
		}
		else if (m_MigrateEntityCallback != null)
		{
			sPMigrateEntityCallbackResult = GetEntityMigrationDataFromNewCallback(context, entity);
		}
		else
		{
			ULS.SendTraceTag(5325791u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Configuration error. No migrator configured.", LogPrefix());
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Failure;
		}
		if (SPMigrateEntityCallbackResult.Success == sPMigrateEntityCallbackResult && entity.IsAlreadyMigrated)
		{
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.AlreadyMigrated;
		}
		else if (SPMigrateEntityCallbackResult.Success == sPMigrateEntityCallbackResult)
		{
			if (string.IsNullOrEmpty(entity.MigratedKey))
			{
				ULS.SendTraceTag(5325792u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Couldn't find new key for entity. {1}.", LogPrefix(), entity.LogString());
				sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Failure;
			}
			else if (entity.MigratedKeyBytes == null)
			{
				ULS.SendTraceTag(5325793u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Couldn't find new key bytes for entity. {1}.", LogPrefix(), entity.LogString());
				sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Failure;
			}
			else if (!flag)
			{
				CacheEntityMigrationData(entity);
			}
		}
		return sPMigrateEntityCallbackResult;
	}

	private bool MigrateUserHelper(SPClaimMigrationContext context, SPUser user)
	{
		if (context == null)
		{
			ULS.SendTraceTag(6943771u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context is null.");
			throw new ArgumentNullException("context");
		}
		if (null == context.WebApplication)
		{
			ULS.SendTraceTag(6943772u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context's WebApplication property is null.");
			throw new ArgumentException(null, "context");
		}
		if (context.WebApplication.Id != m_WebApplication.Id)
		{
			ULS.SendTraceTag(6943773u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context's WebApplication property does not match this web applicaiton. Context WebApplication: '{0}', Initialized WebApplication: '{1}'.", context.WebApplication.Id, m_WebApplication.Id);
			throw new ArgumentException(null, "context");
		}
		if (user == null)
		{
			ULS.SendTraceTag(6943774u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The user is null.");
			throw new ArgumentNullException("user");
		}
		ULS.SendTraceTag(5325794u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Verbose, "{0}, SPUser '{1}': Starting migration of user.", LogPrefix(), user.ID);
		SPMigrationEntity sPMigrationEntity = new SPMigrationEntity(user);
		SPMigrateEntityCallbackResult sPMigrateEntityCallbackResult = MigrateEntity(context, sPMigrationEntity);
		if (sPMigrateEntityCallbackResult == SPMigrateEntityCallbackResult.Failure)
		{
			ULS.SendTraceTag(5325795u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}, SPUser '{1}': Could not get migration data for entity so SKIPPING. Check migrator for further logs. {2}", LogPrefix(), user.ID, sPMigrationEntity.LogString());
			m_LoggingData.UserFailedCount++;
			LogEntityFailure(context, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return false;
		}
		if (SPMigrateEntityCallbackResult.FailureInvalidContext == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5895326u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Context for migration was marked as invalid. Check migrator for further logs. {1}", LogPrefix(), sPMigrationEntity.LogString());
			m_LoggingData.UserFailedCount++;
			LogEntityFailure(context, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return false;
		}
		if (SPMigrateEntityCallbackResult.FailureCorruptEntityData == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5895327u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: User was marked as corrupt Check migrator for further logs. {1}", LogPrefix(), sPMigrationEntity.LogString());
			m_LoggingData.UserFailedCount++;
			LogEntityFailure(context, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return false;
		}
		if (SPMigrateEntityCallbackResult.UnmigratedNotInSourceFormat == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5895328u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}, SPUser '{1}': Entity was not in source format so can't migrate. Check migrator for further logs. {2}", LogPrefix(), user.ID, sPMigrationEntity.LogString());
			m_LoggingData.UserNotInSourceFormatCount++;
			LogEntityFailure(context, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return true;
		}
		if (SPMigrateEntityCallbackResult.UnmigratedUnhandledEntityData == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5895329u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Entity is marked unmigrated as the enity data was unhandled. {1}", LogPrefix(), sPMigrationEntity.LogString());
			m_LoggingData.UserUnhandledCount++;
			LogEntityFailure(context, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return true;
		}
		if (SPMigrateEntityCallbackResult.UnmigratedIgnored == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5895330u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "{0}: Entity is marked unmigrated as the enity data was ignored. {1}", LogPrefix(), sPMigrationEntity.LogString());
			m_LoggingData.UserIgnoredCount++;
			LogEntityFailure(context, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return true;
		}
		if (SPMigrateEntityCallbackResult.Skipped == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5325824u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "{0}, SPUser '{1}': Entity is marked as to be skipped so SKIPPING. {2}", LogPrefix(), user.ID, sPMigrationEntity.LogString());
			m_LoggingData.UserSkipped++;
			return true;
		}
		if (SPMigrateEntityCallbackResult.AlreadyMigrated == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5325825u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "{0}, SPUser '{1}': Entity is already in proper state so skipping. {2}", LogPrefix(), user.ID, sPMigrationEntity.LogString());
			m_LoggingData.UserAlreadyMigrated++;
			return true;
		}
		if (251 < sPMigrationEntity.MigratedName.Length)
		{
			ULS.SendTraceTag(5325826u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}, SPUser '{1}': New name for entity is too long to use so SKIPPING. {2}", LogPrefix(), user.ID, sPMigrationEntity.LogString());
			m_LoggingData.UserFailedCount++;
			LogEntityFailure(context, sPMigrationEntity, SPMigrateEntityCallbackResult.Failure);
			return false;
		}
		if (SPMigrateEntityCallbackResult.Success != sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5895331u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}, SPUser '{1}': Unknown status. Status: '{2}', {3}", LogPrefix(), user.ID, sPMigrateEntityCallbackResult, sPMigrationEntity.LogString());
			m_LoggingData.UserFailedCount++;
			LogEntityFailure(context, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return false;
		}
		bool result = true;
		try
		{
			BuildSqlRequestForEntity(sPMigrationEntity);
			m_LoggingData.UserPendingCount++;
		}
		catch (Exception ex)
		{
			result = false;
			m_LoggingData.UserFailedCount++;
			string text = SPUtility.ExceptionTraceString(ex, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected);
			ULS.SendTraceTag(5325827u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}, SPUser '{1}': Could not build SQL query for entity. {2} Exception: '{3}' at '{4}'.", LogPrefix(), user.ID, sPMigrationEntity.LogString(), ex, text);
		}
		ULS.SendTraceTag(5325828u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Verbose, "{0}, SPUser '{1}': Ended migration of user.", LogPrefix(), user.ID);
		return result;
	}

	private bool MigrateSiteHelper(SPSite site)
	{
		if (site == null)
		{
			ULS.SendTraceTag(6943775u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The site is null.");
			throw new ArgumentNullException("site");
		}
		m_Site = site;
		ULS.SendTraceTag(5325829u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Starting migration of site.", LogPrefix());
		bool flag = true;
		m_UserInfoList = site.RootWeb.SiteUserInfoList;
		m_UserInfoListLoginColumnName = m_UserInfoList.Fields.GetFieldByInternalName("Name").ColName;
		m_UserInfoListDeleteColumnName = m_UserInfoList.Fields.GetFieldByInternalName("Deleted").ColName;
		SPClaimMigrationContext context = new SPClaimMigrationContext(m_Site);
		foreach (SPUser siteUser in m_Site.RootWeb.SiteUsers)
		{
			if (siteUser == null)
			{
				continue;
			}
			try
			{
				if (!MigrateUserHelper(context, siteUser))
				{
					flag = false;
				}
			}
			catch (Exception ex)
			{
				flag = false;
				m_LoggingData.UserFailedCount++;
				string text = SPUtility.ExceptionTraceString(ex, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected);
				ULS.SendTraceTag(5325830u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}, SPUser '{1}': Could not get migration data for account. Skipping this user. Exception: '{2}' at '{3}'.", LogPrefix(), siteUser.ID, ex, text);
			}
			ExecuteSqlRequestIfNeeded();
		}
		if (!string.IsNullOrEmpty(m_SqlBatch.CommandText))
		{
			flag = ExecuteSqlRequest() && flag;
		}
		ULS.SendTraceTag(5325831u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Ended migration of site. Success: '{1}'", LogPrefix(), flag);
		m_Site = null;
		return flag;
	}

	private bool MigrateSingleDatabaseHelper(SPContentDatabase database)
	{
		if (null == database)
		{
			ULS.SendTraceTag(6943776u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The database is null.");
			throw new ArgumentNullException("database");
		}
		m_ContentDatabase = database;
		ULS.SendTraceTag(5325832u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Starting migration of database.", LogPrefix());
		bool result = true;
		m_SqlBatch = new SqlCommand();
		try
		{
			foreach (SPSite site in database.Sites)
			{
				if (site == null)
				{
					continue;
				}
				try
				{
					m_LoggingData.SPSiteCount++;
					if (!MigrateSiteHelper(site))
					{
						result = false;
					}
				}
				catch (Exception ex)
				{
					result = false;
					string text = SPUtility.ExceptionTraceString(ex, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected);
					ULS.SendTraceTag(5325833u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Could not properly migrate site. Exception: '{1}' at '{2}'.", LogPrefix(), ex, text);
				}
				finally
				{
					site.Dispose();
				}
			}
		}
		finally
		{
			m_SqlBatch.Dispose();
			m_SqlBatch = null;
		}
		ULS.SendTraceTag(5325834u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "SPWebApplication '{0}', SPContentDatabase '{1}': Ended migration of database.", m_WebApplication.DisplayName, database.DisplayName);
		m_ContentDatabase = null;
		return result;
	}

	private bool MigrateMultipleDatabaseHelper()
	{
		ULS.SendTraceTag(5325835u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Starting migration of SPContentDatabase(s).", LogPrefix());
		bool result = true;
		foreach (SPContentDatabase migrateContentDatabase in GetMigrateContentDatabases())
		{
			if (null == migrateContentDatabase)
			{
				continue;
			}
			try
			{
				m_LoggingData.ContentDatabaseCount++;
				if (!MigrateSingleDatabaseHelper(migrateContentDatabase))
				{
					ULS.SendTraceTag(5325836u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}, SPContentDatabase '{1}': Did not successfully migrate database.", LogPrefix(), migrateContentDatabase.Id);
					result = false;
				}
			}
			catch (Exception ex)
			{
				result = false;
				string text = SPUtility.ExceptionTraceString(ex, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected);
				ULS.SendTraceTag(5325837u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}, SPContentDatabase '{1}': Could not properly migrate content database. Exception: '{2}' at '{3}' ", LogPrefix(), migrateContentDatabase.Id, ex, text);
			}
		}
		ULS.SendTraceTag(5325838u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Ended migration of SPContentDatabase(s).", LogPrefix());
		return result;
	}

	private bool MigrateSecurityPolicy(string zoneName, SPPolicyCollection policyCollection, SPPolicy policy, out bool updatedPolicyCollection)
	{
		if (string.IsNullOrEmpty(zoneName))
		{
			ULS.SendTraceTag(6943777u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The zoneName is null or empty.");
			throw new ArgumentNullException("zoneName");
		}
		if (policyCollection == null)
		{
			ULS.SendTraceTag(6943778u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The policyCollection is null.");
			throw new ArgumentNullException("policyCollection");
		}
		if (policy == null)
		{
			ULS.SendTraceTag(6943779u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The policy is null.");
			throw new ArgumentNullException("policy");
		}
		ULS.SendTraceTag(5325839u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Starting migration of policy.", LogPrefix(zoneName, policy));
		SPMigrationEntity sPMigrationEntity = new SPMigrationEntity(policy);
		updatedPolicyCollection = false;
		SPMigrateEntityCallbackResult sPMigrateEntityCallbackResult = MigrateEntity(sPMigrationEntity);
		if (sPMigrateEntityCallbackResult == SPMigrateEntityCallbackResult.Failure)
		{
			ULS.SendTraceTag(5325840u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Could not get migration data for entity so SKIPPING. Check migrator for further logs. {1}", LogPrefix(zoneName, policy), sPMigrationEntity.LogString());
			m_LoggingData.UserFailedCount++;
			return false;
		}
		if (SPMigrateEntityCallbackResult.FailureInvalidContext == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5895360u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Context for migration was marked as invalid. Check migrator for further logs. {1}", LogPrefix(zoneName, policy), sPMigrationEntity.LogString());
			m_LoggingData.UserFailedCount++;
			LogEntityFailure(null, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return false;
		}
		if (SPMigrateEntityCallbackResult.FailureCorruptEntityData == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5895361u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: User was marked as corrupt Check migrator for further logs. {1}", LogPrefix(zoneName, policy), sPMigrationEntity.LogString());
			m_LoggingData.UserFailedCount++;
			LogEntityFailure(null, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return false;
		}
		if (SPMigrateEntityCallbackResult.UnmigratedNotInSourceFormat == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5895362u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Entity was not in source format so can't migrate. Check migrator for further logs. {1}", LogPrefix(zoneName, policy), sPMigrationEntity.LogString());
			m_LoggingData.UserNotInSourceFormatCount++;
			LogEntityFailure(null, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return true;
		}
		if (SPMigrateEntityCallbackResult.UnmigratedUnhandledEntityData == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5895363u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Entity is marked unmigrated as the enity data was unhandled. {1}", LogPrefix(zoneName, policy), sPMigrationEntity.LogString());
			m_LoggingData.UserUnhandledCount++;
			LogEntityFailure(null, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return true;
		}
		if (SPMigrateEntityCallbackResult.UnmigratedIgnored == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5895364u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Entity is marked unmigrated as the enity data was ignored. {1}", LogPrefix(zoneName, policy), sPMigrationEntity.LogString());
			m_LoggingData.UserIgnoredCount++;
			LogEntityFailure(null, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return true;
		}
		if (SPMigrateEntityCallbackResult.Skipped == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5325841u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "{0}: Entity is marked as to be skipped so SKIPPING. {1}", LogPrefix(zoneName, policy), sPMigrationEntity.LogString());
			m_LoggingData.UserSkipped++;
			return true;
		}
		if (SPMigrateEntityCallbackResult.AlreadyMigrated == sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5325842u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "{0}: Entity is already in proper state so skipping. {1}", LogPrefix(zoneName, policy), sPMigrationEntity.LogString());
			m_LoggingData.UserAlreadyMigrated++;
			return true;
		}
		if (251 < sPMigrationEntity.MigratedName.Length)
		{
			ULS.SendTraceTag(5325843u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: New name for entity is too long to use so SKIPPING. {1}", LogPrefix(zoneName, policy), sPMigrationEntity.LogString());
			m_LoggingData.UserFailedCount++;
			LogEntityFailure(null, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return false;
		}
		if (SPMigrateEntityCallbackResult.Success != sPMigrateEntityCallbackResult)
		{
			ULS.SendTraceTag(5895365u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Unknown status. {1}", LogPrefix(zoneName, policy), sPMigrationEntity.LogString());
			m_LoggingData.UserFailedCount++;
			LogEntityFailure(null, sPMigrationEntity, sPMigrateEntityCallbackResult);
			return false;
		}
		bool result = true;
		if (policyCollection[sPMigrationEntity.MigratedName] != null)
		{
			policyCollection.Remove(sPMigrationEntity.MigratedName);
		}
		if (!policy.MigrateUser(sPMigrationEntity.MigratedName, sPMigrationEntity.MigratedKeyBytes))
		{
			ULS.SendTraceTag(5325844u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Failure to migrate policy. {1}.", LogPrefix(zoneName, policy), sPMigrationEntity.LogString());
			result = false;
		}
		else
		{
			updatedPolicyCollection = true;
		}
		ULS.SendTraceTag(5325845u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: End migration of policy.", LogPrefix(zoneName, policy));
		return result;
	}

	private bool MigrateSecurityPolicyCollection(string zoneName, SPPolicyCollection policyCollection, out bool hasChanged)
	{
		bool result = true;
		bool updatedPolicyCollection = false;
		string value = new SecurityIdentifier(WellKnownSidType.LocalServiceSid, null).Translate(typeof(NTAccount)).Value;
		List<SPPolicy> list = new List<SPPolicy>();
		hasChanged = false;
		foreach (SPPolicy item in policyCollection)
		{
			list.Add(item);
		}
		foreach (SPPolicy item2 in list)
		{
			if (policyCollection.m_ZoneId != -1 || !string.Equals(item2.UserName, value, StringComparison.OrdinalIgnoreCase))
			{
				if (!MigrateSecurityPolicy(zoneName, policyCollection, item2, out updatedPolicyCollection))
				{
					result = false;
				}
				if (updatedPolicyCollection)
				{
					hasChanged = true;
					policyCollection.UpdateDictionaries();
				}
			}
		}
		return result;
	}

	private bool MigrateSecurityPolicies()
	{
		bool result = true;
		bool flag = false;
		bool hasChanged = false;
		foreach (KeyValuePair<int, SPPolicyCollection> securityPolicy in m_WebApplication.m_SecurityPolicies)
		{
			string zoneName = m_WebApplication.GetZoneName((SPUrlZone)securityPolicy.Key);
			if (!MigrateSecurityPolicyCollection(zoneName, securityPolicy.Value, out hasChanged))
			{
				result = false;
			}
			flag = flag || hasChanged;
		}
		if (flag)
		{
			m_WebApplication.Update();
		}
		return result;
	}

	private bool MigrateThirdPartyData()
	{
		bool result = true;
		if (MigrationCache.Count != 0)
		{
			try
			{
				ULS.SendTraceTag(5325846u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Starting call to third party migrators.", LogPrefix());
				SPFarm.ThirdPartyMigrate(MigrationCache.Values, enforceSidHistoryIfPossible: false);
				ULS.SendTraceTag(5325847u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Ended call to third party migrators.", LogPrefix());
			}
			catch (Exception ex)
			{
				result = false;
				string text = SPUtility.ExceptionTraceString(ex, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected);
				ULS.SendTraceTag(5325848u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Calling third party migrators failed. Exception: '{1}' at '{2}'.", LogPrefix(), ex, text);
			}
		}
		return result;
	}

	private void LogEntityFailure(SPClaimMigrationContext context, SPMigrationEntity entity, SPMigrateEntityCallbackResult migrationResult)
	{
		if (m_UserDataLogFile != null)
		{
			string text = null;
			text = migrationResult switch
			{
				SPMigrateEntityCallbackResult.Failure => "Failure", 
				SPMigrateEntityCallbackResult.Success => "Success", 
				SPMigrateEntityCallbackResult.AlreadyMigrated => "AlreadyMigrated", 
				SPMigrateEntityCallbackResult.Skipped => "Skipped", 
				SPMigrateEntityCallbackResult.FailureInvalidContext => "InvalidContext", 
				SPMigrateEntityCallbackResult.FailureCorruptEntityData => "CorruptEntity", 
				SPMigrateEntityCallbackResult.UnmigratedUnhandledEntityData => "UnhandledEntity", 
				SPMigrateEntityCallbackResult.UnmigratedNotInSourceFormat => "NotInSourceFormat", 
				SPMigrateEntityCallbackResult.UnmigratedIgnored => "Ingored", 
				_ => "Failure", 
			};
			if (context != null && context.Site != null)
			{
				m_UserDataLogFile.WriteLine("{0},{1},{2},{3}", context.Site.ID, entity.Name, entity.Key, text);
			}
			else
			{
				m_UserDataLogFile.WriteLine("{0},{1},{2},{3}", m_WebApplication, entity.Name, entity.Key, text);
			}
		}
	}

	private bool Setup()
	{
		bool flag = true;
		if (m_MigrationInputParameters != null && null != m_MigrationInputParameters.Account)
		{
			bool permissionsHaveChanged = false;
			try
			{
				m_WebApplication.AddMigrateUserToClaimsPolicy(m_MigrationInputParameters.Account.Value, out permissionsHaveChanged, out m_Policy, out m_PolicyRole);
				if (!permissionsHaveChanged)
				{
					m_MigrationInputParameters.RemoveAccountPermissionsAfter = false;
				}
				else
				{
					m_WebApplication.Update();
				}
			}
			catch (Exception)
			{
				ULS.SendTraceTag(5325849u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Problem adding permissions for the account. Account '{1}'", LogPrefix(), m_MigrationInputParameters.Account);
				flag = false;
			}
		}
		if (flag && !CurrentUserCanMigrateUsers())
		{
			ULS.SendTraceTag(5325850u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Current user does not have permissions to run migration.", LogPrefix());
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		if (flag && m_MigrateEntityCallback != null)
		{
			try
			{
				if (!m_MigrateEntityCallback.IntializaForWebApplication(m_WebApplication))
				{
					flag = false;
					ULS.SendTraceTag(5325851u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Migrator doesn't support web applicaiton configuration.", LogPrefix());
				}
				else
				{
					flag = true;
				}
			}
			catch (Exception ex2)
			{
				flag = false;
				ULS.SendTraceTag(5325852u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Could not properly initialize the web application for migration. Exception: '{1}'", LogPrefix(), ex2);
				throw;
			}
		}
		if (flag && m_MigrationInputParameters != null && !string.IsNullOrEmpty(m_MigrationInputParameters.LoggingDirectory))
		{
			DirectoryInfo directoryInfo = null;
			try
			{
				Guid guid = Guid.NewGuid();
				directoryInfo = new DirectoryInfo(m_MigrationInputParameters.LoggingDirectory);
				directoryInfo.GetFiles();
				string text = Path.Combine(m_MigrationInputParameters.LoggingDirectory, string.Format(CultureInfo.InvariantCulture, "migration-log-{0}.txt", new object[1] { guid.ToString() }));
				FileInfo fileInfo = new FileInfo(text);
				FileStream stream = fileInfo.OpenWrite();
				m_UserDataLogFile = new StreamWriter(stream);
				m_UserDataLogFile.WriteLine("# context,userName,useKey,failureType");
				ULS.SendTraceTag(5895366u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Using log file for migration. LogFile: '{1}'.", LogPrefix(), text);
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(5895367u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Could not open log file. Exception: '{1}'", LogPrefix(), ex3);
				m_UserDataLogFile = null;
				flag = false;
			}
		}
		return flag;
	}

	private bool Cleanup()
	{
		bool result = true;
		if (m_MigrationInputParameters != null && null != m_MigrationInputParameters.Account && m_MigrationInputParameters.RemoveAccountPermissionsAfter)
		{
			try
			{
				ULS.SendTraceTag(5325853u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "{0}: Removing user 'Full Control' rights.", LogPrefix());
				m_Policy.PolicyRoleBindings.RemoveById(m_PolicyRole.Id);
				if (m_Policy.PolicyRoleBindings.Count == 0)
				{
					m_WebApplication.Policies.Remove(m_Policy.UserName);
				}
				m_WebApplication.Update();
				ULS.SendTraceTag(5325854u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "{0}: User has had 'Full Control' rights removed.", LogPrefix());
			}
			catch (Exception)
			{
				result = false;
				if (m_MigrationInputParameters.RemoveAccountPermissionsAfter)
				{
					ULS.SendTraceTag(5325855u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: User has been granted 'Full Control' rights which should have been removed but have not. Please corect this.", LogPrefix());
				}
				throw;
			}
		}
		if (m_UserDataLogFile != null)
		{
			m_UserDataLogFile.Flush();
			m_UserDataLogFile.BaseStream.Dispose();
		}
		return result;
	}

	public bool Run()
	{
		ULS.SendTraceTag(5325856u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.High, "{0}: Starting migration of web application.", LogPrefix());
		bool flag = true;
		if (!Setup())
		{
			flag = false;
			ULS.SendTraceTag(5325857u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Setup failed.", LogPrefix());
		}
		if (flag && (m_MigrationInputParameters == null || m_MigrationInputParameters.MigrateSites))
		{
			try
			{
				if (!MigrateMultipleDatabaseHelper())
				{
					flag = false;
				}
			}
			catch (Exception ex)
			{
				flag = false;
				string text = SPUtility.ExceptionTraceString(ex, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected);
				ULS.SendTraceTag(5325858u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Could not properly migrate SPContentDatabases. Exception: '{1}' at '{2}' ", LogPrefix(), ex, text);
			}
		}
		if (flag && (m_MigrationInputParameters == null || m_MigrationInputParameters.MigrateSecurityPolicies))
		{
			try
			{
				if (!MigrateSecurityPolicies())
				{
					flag = false;
				}
			}
			catch (Exception ex2)
			{
				flag = false;
				string text2 = SPUtility.ExceptionTraceString(ex2, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected);
				ULS.SendTraceTag(5325859u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Could not properly migrate Policy. Exception: '{1}' at '{2}' ", LogPrefix(), ex2, text2);
			}
			m_WebApplication.LogSecurityPolicyChange(SPChangeSecurityPolicy.Flags.Migration);
		}
		if (!MigrateThirdPartyData())
		{
			flag = false;
		}
		if (!Cleanup())
		{
			flag = false;
			ULS.SendTraceTag(5325888u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "{0}: Cleanup failed.", LogPrefix());
		}
		ULS.SendTraceTag(5325889u, ULSCat.msoulscat_WSS_Migrate, flag ? ULSTraceLevel.High : ULSTraceLevel.Unexpected, "{0}: Ended migration of web application{1}. Statistics: ContentDatabases '{2}', Site Collections '{3}', Users Succeeded '{4}', Users AlreadyMigrated '{5}', Users Failed '{6}', Users Not In Source Format: '{7}', Users Not Handled: '{8}', Users Skipped: '{9}', Users Ignored: '{10}'.", LogPrefix(), (!flag) ? " and errors were reported. Please see log for specifics" : string.Empty, m_LoggingData.ContentDatabaseCount, m_LoggingData.SPSiteCount, m_LoggingData.UserSucceededCount, m_LoggingData.UserAlreadyMigrated, m_LoggingData.UserFailedCount, m_LoggingData.UserNotInSourceFormatCount, m_LoggingData.UserUnhandledCount, m_LoggingData.UserSkipped, m_LoggingData.UserIgnoredCount);
		return flag;
	}
}

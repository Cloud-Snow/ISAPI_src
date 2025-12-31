using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles.ADImport;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Manages all data source connections for the current service context.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ConnectionManager : IEnumerable<Connection>, IEnumerable
{
	private Hashtable m_htConnections;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_partitionID;

	internal MossConnection mossConnection;

	/// <summary>Retrieves a <see cref="T:Microsoft.Office.Server.UserProfiles.Connection" /> object with the specified display name.</summary>
	/// <param name="displayName"></param>
	public Connection this[string displayName]
	{
		get
		{
			if (displayName != null)
			{
				return (Connection)m_htConnections[displayName];
			}
			return null;
		}
	}

	/// <summary>Gets a count of all existing data source connections.</summary>
	public int Count => m_htConnections.Count;

	internal MossConnection MossConnection => mossConnection;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy => m_UserProfileApplicationProxy;

	internal ProfilePropertyManager ProfilePropertyManager => ProfilePropertyManager.Get(m_UserProfileApplicationProxy, m_partitionID);

	internal Guid PartitionID => m_partitionID;

	internal ConnectionManager(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException(StringResourceManager.GetString("Exception_DataSource_cs49"));
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), partitionID);
	}

	internal ConnectionManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		Initialize(userProfileApplicationProxy, partitionID);
	}

	private void Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException(StringResourceManager.GetString("Exception_DataSource_cs50"));
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
		LoadConnections();
	}

	public DirectoryServiceConnection AddLdapConnection(ConnectionType type, string displayName, string server, int port, bool useSSL, string accountUsername, SecureString accountPassword, string userIDAttribute, string providerName, List<DirectoryServiceNamingContext> namingContexts, string spsClaimProviderTypeValue, string spsClaimProviderIdValue)
	{
		if (m_htConnections.ContainsKey(displayName))
		{
			throw new DuplicateEntryException(StringResourceManager.GetString("Exception_DataSource_cs33"));
		}
		DirectoryServiceConnection directoryServiceConnection = new LdapDirectoryConnection(this, type, displayName, server, port, useSSL, accountUsername, accountPassword, userIDAttribute, providerName, namingContexts, spsClaimProviderTypeValue, spsClaimProviderIdValue);
		directoryServiceConnection.Update();
		m_htConnections.Add(displayName, directoryServiceConnection);
		return directoryServiceConnection;
	}

	internal void AddActiveDirectoryImportConnection(ConnectionType type, Guid dcId, string displayName, string server, bool useSSL, bool useDisabledFilter, string ldapFilter, string accountDomain, string accountUsername, SecureString accountPassword, List<DirectoryServiceNamingContext> namingContexts, string spsClaimProviderTypeValue, string spsClaimProviderIdValue, string adClaimIDMapAttribute)
	{
		AddActiveDirectoryImportConnection(type, dcId, displayName, server, useSSL, useDisabledFilter, ldapFilter, accountDomain, accountUsername, accountPassword, namingContexts, null, spsClaimProviderTypeValue, spsClaimProviderIdValue, adClaimIDMapAttribute);
	}

	internal void AddActiveDirectoryImportConnection(ConnectionType type, Guid dcId, string displayName, string server, bool useSSL, bool useDisabledFilter, string ldapFilter, string accountDomain, string accountUsername, SecureString accountPassword, List<DirectoryServiceNamingContext> namingContexts, List<bool> filterOutUnlicensed, string spsClaimProviderTypeValue, string spsClaimProviderIdValue, string adClaimIDMapAttribute)
	{
		if (m_htConnections.ContainsKey(displayName))
		{
			throw new DuplicateEntryException(StringResourceManager.GetString("Exception_DataSource_cs33"));
		}
		if (type != ConnectionType.ActiveDirectoryImport)
		{
			throw new ArgumentException("Type of Connection being added is wrong", "type");
		}
		ActiveDirectoryImportConnection activeDirectoryImportConnection = new ActiveDirectoryImportConnection(this, dcId, displayName, server, useSSL, useDisabledFilter, ldapFilter, accountDomain, accountUsername, accountPassword, namingContexts, filterOutUnlicensed, spsClaimProviderTypeValue, spsClaimProviderIdValue, adClaimIDMapAttribute);
		activeDirectoryImportConnection.Update();
		m_htConnections.Add(displayName, activeDirectoryImportConnection);
	}

	public DirectoryServiceConnection AddActiveDirectoryConnection(ConnectionType type, string displayName, string server, bool useSSL, string accountDomain, string accountUsername, SecureString accountPassword, List<DirectoryServiceNamingContext> namingContexts, string spsClaimProviderTypeValue, string spsClaimProviderIdValue)
	{
		return AddActiveDirectoryConnection(type, displayName, server, useSSL, accountDomain, accountUsername, accountPassword, namingContexts, spsClaimProviderTypeValue, spsClaimProviderIdValue, null);
	}

	public DirectoryServiceConnection AddActiveDirectoryConnection(ConnectionType type, string displayName, string server, bool useSSL, string accountDomain, string accountUsername, SecureString accountPassword, List<DirectoryServiceNamingContext> namingContexts, string spsClaimProviderTypeValue, string spsClaimProviderIdValue, string adClaimIDMapAttribute)
	{
		if (m_htConnections.ContainsKey(displayName))
		{
			throw new DuplicateEntryException(StringResourceManager.GetString("Exception_DataSource_cs33"));
		}
		DirectoryServiceConnection directoryServiceConnection = new ActiveDirectoryConnection(this, type, displayName, server, useSSL, accountDomain, accountUsername, accountPassword, namingContexts, spsClaimProviderTypeValue, spsClaimProviderIdValue, adClaimIDMapAttribute);
		directoryServiceConnection.Update();
		m_htConnections.Add(displayName, directoryServiceConnection);
		return directoryServiceConnection;
	}

	public BusinessDataCatalogConnection AddBusinessDataCatalogConnection(string displayName, string systemName, string entityName, string entityNamespace, string profilePropertyName, string filterName, string mappedPropertyAttributeName, List<DSMLAttribute> attributeList)
	{
		if (m_htConnections.ContainsKey(displayName))
		{
			throw new DuplicateEntryException(StringResourceManager.GetString("Exception_DataSource_cs33"));
		}
		BusinessDataCatalogConnection businessDataCatalogConnection = new BusinessDataCatalogConnection(this, displayName, systemName, entityName, entityNamespace, profilePropertyName, filterName, mappedPropertyAttributeName, attributeList);
		businessDataCatalogConnection.Update();
		m_htConnections.Add(displayName, businessDataCatalogConnection);
		return businessDataCatalogConnection;
	}

	/// <summary>Determines whether a data source connection with the specified display name exists.</summary>
	/// <param name="displayName"></param>
	public bool Contains(string displayName)
	{
		return m_htConnections.ContainsKey(displayName);
	}

	/// <summary>Retrieves an object that can iterate through each data source connection in the current service context.</summary>
	public IEnumerator<Connection> GetEnumerator()
	{
		foreach (Connection value in m_htConnections.Values)
		{
			yield return value;
		}
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		foreach (Connection value in m_htConnections.Values)
		{
			yield return value;
		}
	}

	internal void AdminCheck(string message)
	{
		if (!ProfileManagerBase.CanManagePeople(m_UserProfileApplicationProxy))
		{
			throw new UnauthorizedAccessException(message);
		}
	}

	internal void LoadConnections()
	{
		m_htConnections = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		if (!(null == UserProfileApplicationProxy) && UserProfileApplicationProxy.NoILMUsed)
		{
			LoadActiveDirectoryImportConnections();
		}
	}

	private void LoadActiveDirectoryImportConnections()
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = null;
		try
		{
			userProfileApplication = UserProfileApplicationProxy.UserProfileApplication;
		}
		catch
		{
			return;
		}
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection userProfileADImportMappingCollection = new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection(userProfileApplication);
		foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping item2 in userProfileADImportMappingCollection)
		{
			string accountDomain = item2.UserName.Substring(0, item2.UserName.IndexOf('\\'));
			string accountUsername = item2.UserName.Substring(checked(item2.UserName.IndexOf('\\') + 1));
			SecureString passwordNoThrow = item2.PasswordNoThrow;
			List<DirectoryServiceNamingContext> list = new List<DirectoryServiceNamingContext>();
			List<string> list2 = new List<string>();
			List<string> containersExcluded = new List<string>();
			List<bool> list3 = new List<bool>();
			List<string> preferredDomainControllers = new List<string>();
			foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU importOU in item2.ImportOUs)
			{
				list2.Add(importOU.OU);
				list3.Add(importOU.FilterOutUnlicensed);
			}
			DirectoryServiceNamingContext item = new DirectoryServiceNamingContext(item2.RootDn, item2.RootDn, isDomain: true, Guid.Empty, list2, containersExcluded, preferredDomainControllers, useOnlyPreferredDomainControllers: false, isConfigurationNamingContext: false);
			list.Add(item);
			ActiveDirectoryImportConnection activeDirectoryImportConnection = new ActiveDirectoryImportConnection(this, item2.DcId, item2.ConnectionName, item2.DcName, item2.UseSSL, item2.UseDisabledFilter, item2.Filter, accountDomain, accountUsername, passwordNoThrow, list, list3, null, null, null);
			if (!m_htConnections.ContainsKey(activeDirectoryImportConnection.DisplayName))
			{
				m_htConnections.Add(activeDirectoryImportConnection.DisplayName, activeDirectoryImportConnection);
				continue;
			}
			throw new InvalidDataException("Duplicate connection '" + activeDirectoryImportConnection.DisplayName + "' found: it must be removed from the Profile Database!");
		}
	}

	private void LoadBusinessDataCatalogConnections()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetBusinessDataCatalogConnections");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
		if (sqlDataReader.HasRows)
		{
			int ordinal = sqlDataReader.GetOrdinal("DisplayName");
			int ordinal2 = sqlDataReader.GetOrdinal("SystemName");
			int ordinal3 = sqlDataReader.GetOrdinal("EntityName");
			int ordinal4 = sqlDataReader.GetOrdinal("EntityNamespace");
			int ordinal5 = sqlDataReader.GetOrdinal("FilterName");
			int ordinal6 = sqlDataReader.GetOrdinal("ProfilePropertyName");
			int ordinal7 = sqlDataReader.GetOrdinal("MappedAttribute");
			while (sqlDataReader.Read())
			{
				string displayName = sqlDataReader.GetString(ordinal);
				string systemName = sqlDataReader.GetString(ordinal2);
				string entityName = sqlDataReader.GetString(ordinal3);
				string entityNamespace = sqlDataReader.GetString(ordinal4);
				string filterName = sqlDataReader.GetString(ordinal5);
				string profilePropertyName = sqlDataReader.GetString(ordinal6);
				string mappedPropertyAttributeName = sqlDataReader.GetString(ordinal7);
				BusinessDataCatalogConnection businessDataCatalogConnection = new BusinessDataCatalogConnection(this, displayName, systemName, entityName, entityNamespace, profilePropertyName, filterName, mappedPropertyAttributeName, null);
				m_htConnections.Add(businessDataCatalogConnection.DisplayName, businessDataCatalogConnection);
			}
		}
	}

	public void AddImportOU(string connectionServerName, string importOU, bool filterOutUnlicensed)
	{
		string connectionNameFromServerName = GetConnectionNameFromServerName(connectionServerName);
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection.AddImportOU(UserProfileApplicationProxy, connectionNameFromServerName, importOU, filterOutUnlicensed);
	}

	public void RemoveImportOU(string connectionServerName, string importOU)
	{
		string connectionNameFromServerName = GetConnectionNameFromServerName(connectionServerName);
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection.RemoveImportOU(UserProfileApplicationProxy, connectionNameFromServerName, importOU);
	}

	internal static string GetConnectionNameFromServerName(string serverName)
	{
		return serverName.Replace('.', '-');
	}
}

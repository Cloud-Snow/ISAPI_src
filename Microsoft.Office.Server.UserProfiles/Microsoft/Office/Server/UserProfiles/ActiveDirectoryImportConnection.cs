using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles.ADImport;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

public class ActiveDirectoryImportConnection : Connection
{
	internal const int ActiveDirectorySslPort = 636;

	internal const int ActiveDirectoryNonSslPort = 389;

	internal const string mailMAAttribute = "mail";

	private string displayName;

	private string accountDomain;

	private string adClaimIDMapAttribute;

	private string server;

	private bool useSSL;

	private bool useDisabledFilter;

	private string ldapFilter;

	private string accountUsername;

	private SecureString accountPassword;

	private string spsClaimProviderTypeValue;

	private string spsClaimProviderIdValue;

	private List<DirectoryServiceNamingContext> namingContexts;

	private Guid dcId;

	private List<bool> filterOutUnlicensed;

	internal string Server => server;

	internal List<DirectoryServiceNamingContext> NamingContexts
	{
		get
		{
			return namingContexts;
		}
		set
		{
			if (value == null || value.Count == 0)
			{
				throw new ArgumentException("NamingContexts");
			}
			namingContexts = value;
		}
	}

	internal List<bool> FilterOutUnlicensed
	{
		get
		{
			return filterOutUnlicensed;
		}
		set
		{
			filterOutUnlicensed = value;
		}
	}

	internal string AccountDomain => accountDomain;

	internal string AccountUsername => accountUsername;

	internal bool UseSSL
	{
		get
		{
			return useSSL;
		}
		set
		{
			useSSL = value;
		}
	}

	internal bool UseDisabledFilter
	{
		get
		{
			return useDisabledFilter;
		}
		set
		{
			useDisabledFilter = value;
		}
	}

	internal string LdapFilter
	{
		get
		{
			return ldapFilter;
		}
		set
		{
			ldapFilter = value;
		}
	}

	internal override string DisplayNamePrefix => "MOSSADIMPORT-";

	internal ActiveDirectoryImportConnection(ConnectionManager ds, Guid dcId, string displayName, string server, bool useSSL, bool useDisabledFilter, string ldapFilter, string accountDomain, string accountUsername, SecureString accountPassword, List<DirectoryServiceNamingContext> namingContexts, string spsClaimProviderTypeValue, string spsClaimProviderIdValue, string adClaimIDMapAttribute)
		: this(ds, dcId, displayName, server, useSSL, useDisabledFilter, ldapFilter, accountDomain, accountUsername, accountPassword, namingContexts, null, spsClaimProviderTypeValue, spsClaimProviderIdValue, adClaimIDMapAttribute)
	{
	}

	internal ActiveDirectoryImportConnection(ConnectionManager ds, Guid dcId, string displayName, string server, bool useSSL, bool useDisabledFilter, string ldapFilter, string accountDomain, string accountUsername, SecureString accountPassword, List<DirectoryServiceNamingContext> namingContexts, List<bool> filterOutUnlicensed, string spsClaimProviderTypeValue, string spsClaimProviderIdValue, string adClaimIDMapAttribute)
		: base(ds, ConnectionType.ActiveDirectoryImport, displayName)
	{
		this.dcId = dcId;
		this.displayName = displayName;
		this.server = server;
		this.useSSL = useSSL;
		this.useDisabledFilter = useDisabledFilter;
		this.ldapFilter = ldapFilter;
		this.accountDomain = accountDomain;
		this.accountUsername = accountUsername;
		this.accountPassword = accountPassword;
		this.namingContexts = namingContexts;
		this.filterOutUnlicensed = filterOutUnlicensed;
		if (this.filterOutUnlicensed != null && this.namingContexts != null && this.namingContexts.Count > 0 && this.namingContexts[0] != null && this.namingContexts[0].ContainersIncluded != null && this.namingContexts[0].ContainersIncluded.Count != this.filterOutUnlicensed.Count)
		{
			throw new InvalidOperationException("ActiveDirectoryImportConnection constructor: number of Containers Included " + this.namingContexts[0].ContainersIncluded.Count + " does not match number of Filter Out Unlicensed '" + filterOutUnlicensed.Count + "'");
		}
		this.spsClaimProviderTypeValue = spsClaimProviderTypeValue;
		this.spsClaimProviderIdValue = spsClaimProviderIdValue;
		this.adClaimIDMapAttribute = adClaimIDMapAttribute;
	}

	internal ActiveDirectoryImportConnection(ConnectionManager ds, Guid dcId, string displayName, string server, bool useSSL, bool useDisabledFilter, string ldapFilter, string accountDomain, string accountUsername, SecureString accountPassword, string spsClaimProviderTypeValue, string spsClaimProviderIdValue, string adClaimIDMapAttribute)
		: base(ds, ConnectionType.ActiveDirectoryImport, displayName)
	{
		this.dcId = dcId;
		this.displayName = displayName;
		this.server = server;
		this.useSSL = useSSL;
		this.useDisabledFilter = useDisabledFilter;
		this.ldapFilter = ldapFilter;
		this.accountDomain = accountDomain;
		this.accountUsername = accountUsername;
		this.accountPassword = accountPassword;
		this.spsClaimProviderTypeValue = spsClaimProviderTypeValue;
		this.spsClaimProviderIdValue = spsClaimProviderIdValue;
		this.adClaimIDMapAttribute = adClaimIDMapAttribute;
	}

	public override void Update()
	{
		UpdateInternal();
	}

	internal override void UpdateInternal()
	{
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection userProfileADImportMappingCollection = new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection(ds.UserProfileApplicationProxy.UserProfileApplication);
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping userProfileADImportMapping = userProfileADImportMappingCollection[base.DisplayName];
		foreach (DirectoryServiceNamingContext namingContext in namingContexts)
		{
			string distinguishedName = namingContext.DistinguishedName;
			if (userProfileADImportMapping != null)
			{
				if (!string.Equals(userProfileADImportMapping.RootDn, distinguishedName, StringComparison.OrdinalIgnoreCase))
				{
					throw new InvalidOperationException("ADImportConnection::UpdateInternal: cannot change RootDn'" + userProfileADImportMapping.RootDn + "' to '" + distinguishedName + "' during an update!");
				}
				userProfileADImportMappingCollection.SetCredentials(dcId, accountDomain, accountUsername, accountPassword);
				userProfileADImportMappingCollection.UpdateExtendedProperties(dcId, ldapFilter, useSSL, useDisabledFilter);
				userProfileADImportMapping.SyncCookie = null;
			}
			else
			{
				userProfileADImportMappingCollection.Add(dcId, displayName, server, distinguishedName, ldapFilter, useSSL, useDisabledFilter, accountDomain, accountUsername, accountPassword, null);
			}
			if (!string.IsNullOrEmpty(spsClaimProviderTypeValue) && !string.IsNullOrEmpty(spsClaimProviderIdValue))
			{
				Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMappingCollection userProfileADImportPropertyMappingCollection = ADImportPropertyMappings();
				Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping userProfileADImportPropertyMapping = userProfileADImportPropertyMappingCollection["SPS-ClaimProviderType"];
				if (userProfileADImportPropertyMapping != null)
				{
					userProfileADImportPropertyMappingCollection.Remove("SPS-ClaimProviderType");
				}
				userProfileADImportPropertyMappingCollection.AddConstantMapping(spsClaimProviderTypeValue, "SPS-ClaimProviderType", base.Parent.PartitionID);
				Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping userProfileADImportPropertyMapping2 = userProfileADImportPropertyMappingCollection["SPS-ClaimProviderID"];
				if (userProfileADImportPropertyMapping2 != null)
				{
					userProfileADImportPropertyMappingCollection.Remove("SPS-ClaimProviderID");
				}
				userProfileADImportPropertyMappingCollection.AddConstantMapping(spsClaimProviderIdValue, "SPS-ClaimProviderID", base.Parent.PartitionID);
				if (string.IsNullOrEmpty(adClaimIDMapAttribute))
				{
					adClaimIDMapAttribute = "samAccountName";
				}
				Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping userProfileADImportPropertyMapping3 = userProfileADImportPropertyMappingCollection["SPS-ClaimID"];
				if (userProfileADImportPropertyMapping3 != null)
				{
					userProfileADImportPropertyMappingCollection.Remove("SPS-ClaimID");
				}
				userProfileADImportPropertyMappingCollection.Add(adClaimIDMapAttribute, "SPS-ClaimID", base.Parent.PartitionID);
			}
			if (namingContext.ContainersExcluded != null && namingContext.ContainersExcluded.Count > 0)
			{
				userProfileADImportMappingCollection.RemoveImportOUs(dcId, namingContext.ContainersExcluded);
				List<string> containersIncluded = namingContext.ContainersIncluded;
				foreach (string item in namingContext.ContainersExcluded)
				{
					containersIncluded.Remove(item);
				}
				namingContext.ContainersIncluded = containersIncluded;
			}
			userProfileADImportMappingCollection.AddImportOUs(dcId, namingContext.ContainersIncluded, filterOutUnlicensed);
		}
	}

	internal void AddImportOUs(List<string> importOUs)
	{
		AddImportOUs(importOUs, null);
	}

	internal void AddImportOUs(List<string> importOUs, List<bool> filterOutUnlicensedIn)
	{
		if (importOUs == null)
		{
			throw new ArgumentNullException("importOUs");
		}
		if (importOUs.Count <= 0)
		{
			throw new ArgumentException("importOUs");
		}
		for (int i = 0; i < importOUs.Count; i = checked(i + 1))
		{
			importOUs[i] = importOUs[i].ToUpper(CultureInfo.InvariantCulture);
		}
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection userProfileADImportMappingCollection = new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection(ds.UserProfileApplicationProxy.UserProfileApplication);
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping userProfileADImportMapping = userProfileADImportMappingCollection[base.DisplayName];
		if (userProfileADImportMapping == null)
		{
			throw new InvalidDataException("ADImportConnection::AddImportOUs:: cannot find connection with DisplayName '" + displayName + "' to update!");
		}
		foreach (DirectoryServiceNamingContext namingContext in namingContexts)
		{
			string distinguishedName = namingContext.DistinguishedName;
			if (string.Compare(userProfileADImportMapping.RootDn, distinguishedName, StringComparison.OrdinalIgnoreCase) != 0)
			{
				throw new InvalidOperationException("ADImportConnection::AddImportOUs: cannot change RootDn'" + userProfileADImportMapping.RootDn + "' to '" + distinguishedName + "' during an update!");
			}
			userProfileADImportMappingCollection.AddImportOUs(dcId, importOUs, filterOutUnlicensedIn);
		}
	}

	internal void RemoveImportOUs(List<string> importOUs)
	{
		if (importOUs == null)
		{
			throw new ArgumentNullException("importOUs");
		}
		if (importOUs.Count <= 0)
		{
			throw new ArgumentException("importOUs");
		}
		for (int i = 0; i < importOUs.Count; i = checked(i + 1))
		{
			importOUs[i] = importOUs[i].ToUpper(CultureInfo.InvariantCulture);
		}
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection userProfileADImportMappingCollection = new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection(ds.UserProfileApplicationProxy.UserProfileApplication);
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping userProfileADImportMapping = userProfileADImportMappingCollection[base.DisplayName];
		if (userProfileADImportMapping == null)
		{
			throw new InvalidDataException("ADImportConnection::RemoveImportOUs:: cannot find connection with DisplayName '" + displayName + "' to update!");
		}
		foreach (DirectoryServiceNamingContext namingContext in namingContexts)
		{
			string distinguishedName = namingContext.DistinguishedName;
			if (!string.Equals(userProfileADImportMapping.RootDn, distinguishedName, StringComparison.OrdinalIgnoreCase))
			{
				throw new InvalidOperationException("ADImportConnection::RemoveImportOUs: cannot change RootDn'" + userProfileADImportMapping.RootDn + "' to '" + distinguishedName + "' during an update!");
			}
			userProfileADImportMappingCollection.RemoveImportOUs(dcId, importOUs);
		}
	}

	public override void Delete()
	{
		try
		{
			bool isDefaultSchema;
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				string dbSchema;
				SqlSession profileDatabaseSqlSession = base.Parent.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.Parent.PartitionID, out dbSchema, out isDefaultSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, isDefaultSchema ? "profile_ADImportRemoveDCMapping" : "profile_ADImportRemoveDCMappingProperty");
				sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = dcId;
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.Parent.PartitionID;
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			if (!isDefaultSchema)
			{
				using SqlCommand sqlCommand2 = new SqlCommand();
				string dbSchema2;
				SqlSession profileDatabaseSqlSession2 = base.Parent.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(out dbSchema2);
				sqlCommand2.CommandType = CommandType.StoredProcedure;
				sqlCommand2.SetCommandText(dbSchema2, "profile_ADImportRemoveDCMapping");
				sqlCommand2.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = dcId;
				sqlCommand2.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.Parent.PartitionID;
				profileDatabaseSqlSession2.ExecuteNonQuery(sqlCommand2);
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1083279u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActiveDirectoryImportConnection.Delete failed probably due to missing Sproc. Please ensure that psconfig has run successfully if recently patched. Exception: {0}", ex);
			throw;
		}
		base.Parent.LoadConnections();
	}

	internal Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMappingCollection ADImportPropertyMappings()
	{
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection userProfileADImportMappingCollection = new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection(ds.UserProfileApplicationProxy.UserProfileApplication);
		return userProfileADImportMappingCollection[base.DisplayName]?.PropertyMapping;
	}

	public void AddPropertyMapping(string dcAttribute, string profileProperty)
	{
		AddPropertyMapping(dcAttribute, profileProperty, SPServiceApplicationUtilities.DefaultPartitionId);
	}

	public void AddPropertyMapping(string dcAttribute, string profileProperty, Guid partitionId)
	{
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMappingCollection userProfileADImportPropertyMappingCollection = ADImportPropertyMappings();
		if (userProfileADImportPropertyMappingCollection == null)
		{
			throw new InvalidOperationException("AddPropertyMapping: Quitting - no ADImport connections: UserProfileADImportPropertyMappingCollection is null!");
		}
		userProfileADImportPropertyMappingCollection.Add(dcAttribute, profileProperty, partitionId);
	}

	public void AddConstantPropertyMapping(string constantValue, string profileProperty)
	{
		AddConstantPropertyMapping(constantValue, profileProperty, SPServiceApplicationUtilities.DefaultPartitionId);
	}

	public void AddConstantPropertyMapping(string constantValue, string profileProperty, Guid partitionId)
	{
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMappingCollection userProfileADImportPropertyMappingCollection = ADImportPropertyMappings();
		if (userProfileADImportPropertyMappingCollection == null)
		{
			throw new InvalidOperationException("AddConstantPropertyMapping: Quitting - no ADImport connections: UserProfileADImportPropertyMappingCollection is null!");
		}
		userProfileADImportPropertyMappingCollection.AddConstantMapping(constantValue, profileProperty, partitionId);
	}

	public void RemovePropertyMapping(string profileProperty)
	{
		RemovePropertyMapping(profileProperty, SPServiceApplicationUtilities.DefaultPartitionId);
	}

	public void RemovePropertyMapping(string profileProperty, Guid partitionId)
	{
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMappingCollection userProfileADImportPropertyMappingCollection = ADImportPropertyMappings();
		if (userProfileADImportPropertyMappingCollection == null)
		{
			throw new InvalidOperationException("RemovePropertyMapping: Quitting - no ADImport connections: UserProfileADImportPropertyMappingCollection is null!");
		}
		userProfileADImportPropertyMappingCollection.Remove(profileProperty, partitionId);
	}

	internal void SetCredentials(string domain, string username, SecureString password)
	{
		base.Parent.AdminCheck("Access denied! Only SRP admin can update Connection authentication info.");
		DirectoryServiceConnection.ValidateImportAccount(isAD: true, Server, 389, useSSL: false, domain + "\\" + username, password);
		_SetCredentials(domain, username, password);
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection userProfileADImportMappingCollection = new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection(ds.UserProfileApplicationProxy.UserProfileApplication);
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping userProfileADImportMapping = userProfileADImportMappingCollection[base.DisplayName];
		if (userProfileADImportMapping == null)
		{
			throw new InvalidDataException("ADImportConnection::SetCredentials:: cannot find connection with DisplayName '" + displayName + "' to update!");
		}
		foreach (DirectoryServiceNamingContext namingContext in namingContexts)
		{
			string distinguishedName = namingContext.DistinguishedName;
			if (!string.Equals(userProfileADImportMapping.RootDn, distinguishedName, StringComparison.OrdinalIgnoreCase))
			{
				throw new InvalidOperationException("ADImportConnection::SetCredentials: cannot change RootDn'" + userProfileADImportMapping.RootDn + "' to '" + distinguishedName + "' during an update!");
			}
			userProfileADImportMappingCollection.SetCredentials(dcId, accountDomain, accountUsername, accountPassword);
		}
	}

	internal void _SetCredentials(string domain, string username, SecureString password)
	{
		accountDomain = domain;
		accountUsername = username;
		accountPassword = password;
	}
}

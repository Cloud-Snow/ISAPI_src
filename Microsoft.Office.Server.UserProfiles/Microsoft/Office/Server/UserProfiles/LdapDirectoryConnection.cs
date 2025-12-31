using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.ResourceManagement.WebServices;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class LdapDirectoryConnection : DirectoryServiceConnection
{
	internal const string DefaultLDAPUserMapping = "uid";

	private int port;

	private string providerName;

	private string userIDAttribute;

	public string ProviderName
	{
		get
		{
			return providerName;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new InvalidValueException(StringResourceManager.GetString("Exception_DataSource_cs17"));
			}
			if (value.Length > 255)
			{
				throw new InvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_DataSource_cs19"), new object[1] { 255 }));
			}
			providerName = value.Trim();
			base.Changed = true;
		}
	}

	public string UserIDAttribute
	{
		get
		{
			return userIDAttribute;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new ArgumentNullException(StringResourceManager.GetString("Exception_DataSource_cs45"));
			}
			userIDAttribute = value.Trim();
			base.Changed = true;
		}
	}

	public int Port
	{
		get
		{
			return port;
		}
		set
		{
			if (value < 0 || value > 65535)
			{
				throw new InvalidValueException(StringResourceManager.GetString("Exception_DataSource_cs22"));
			}
			port = value;
			base.Changed = true;
		}
	}

	internal override string DisplayNamePrefix => "MOSSLDAP-";

	internal override MAConfiguration.CategoryType Category => base.Type switch
	{
		ConnectionType.LdapIBMDirectoryServer => MAConfiguration.CategoryType.IBMDS, 
		ConnectionType.LdapEdirectory => MAConfiguration.CategoryType.eDirectory, 
		ConnectionType.LdapIPlanet => MAConfiguration.CategoryType.iPlanet, 
		_ => MAConfiguration.CategoryType.Unknown, 
	};

	internal LdapDirectoryConnection(ConnectionManager ds, ConnectionType type, MAConfiguration maConfiguration)
		: base(ds, type, maConfiguration)
	{
		LDAPPrivateConfigurationBase lDAPPrivateConfigurationBase = null;
		if (base.Type == ConnectionType.LdapEdirectory)
		{
			lDAPPrivateConfigurationBase = (LDAPPrivateConfigurationBase)maConfiguration.Configuration;
		}
		else if (base.Type == ConnectionType.LdapIBMDirectoryServer)
		{
			lDAPPrivateConfigurationBase = (LDAPPrivateConfigurationBase)maConfiguration.Configuration;
		}
		else
		{
			if (base.Type != ConnectionType.LdapIPlanet)
			{
				throw new ArgumentException(StringResourceManager.GetString("Exception_DataSource_cs16"), "type");
			}
			lDAPPrivateConfigurationBase = (LDAPPrivateConfigurationBase)maConfiguration.Configuration;
		}
		if (lDAPPrivateConfigurationBase != null)
		{
			UserIDAttribute = "uid";
			Initialize(lDAPPrivateConfigurationBase.DefaultServerName, lDAPPrivateConfigurationBase.DefaultSSLBind, lDAPPrivateConfigurationBase.DefaultLoginUser);
			port = lDAPPrivateConfigurationBase.DefaultPort;
		}
	}

	internal LdapDirectoryConnection(ConnectionManager ds, ConnectionType type, string displayName, string server, int port, bool useSSL, string accountUsername, SecureString accountPassword, string userIdAttribute, string providerName, List<DirectoryServiceNamingContext> namingContexts, string spsClaimProviderTypeValue, string spsClaimProviderIdValue)
		: base(ds, type, displayName, server, useSSL, accountUsername, accountPassword, namingContexts, spsClaimProviderTypeValue, spsClaimProviderIdValue)
	{
		ProviderName = providerName;
		UserIDAttribute = userIdAttribute;
		this.port = port;
	}

	public void SetCredentials(string username, SecureString password)
	{
		base.Parent.AdminCheck("Access denied! Only SRP admin can update Connection authentication info.");
		DirectoryServiceConnection.ValidateImportAccount(isAD: false, base.Server, port, base.UseSSL, username, password);
		_SetCredentials(username, password);
	}

	internal override PrivateConfigurationBase CreatePrivateConfiguration()
	{
		LDAPPrivateConfigurationBase lDAPPrivateConfigurationBase = null;
		if (base.Type == ConnectionType.LdapEdirectory)
		{
			lDAPPrivateConfigurationBase = new LdapEdirectoryPrivateConfiguration();
		}
		else if (base.Type == ConnectionType.LdapIBMDirectoryServer)
		{
			lDAPPrivateConfigurationBase = new LdapIBMDirectoryServerPrivateConfiguration();
		}
		else if (base.Type == ConnectionType.LdapIPlanet)
		{
			lDAPPrivateConfigurationBase = new LdapIPlanetPrivateConfiguration();
		}
		lDAPPrivateConfigurationBase.DefaultServerName = base.Server;
		lDAPPrivateConfigurationBase.DefaultPort = port;
		lDAPPrivateConfigurationBase.DefaultLoginUser = base.AccountUsername;
		lDAPPrivateConfigurationBase.DefaultSSLBind = base.UseSSL;
		return lDAPPrivateConfigurationBase;
	}

	internal override string CreateCustomData(DirectoryServiceNamingContext partition)
	{
		string strLDAPMAString = null;
		switch (base.Type)
		{
		case ConnectionType.LdapIBMDirectoryServer:
			strLDAPMAString = "dsma-partition-data";
			break;
		case ConnectionType.LdapEdirectory:
			strLDAPMAString = "edma-partition-data";
			break;
		case ConnectionType.LdapIPlanet:
			strLDAPMAString = "ipma-partition-data";
			break;
		}
		LDAPMAPartitionCustomData lDAPMAPartitionCustomData = new LDAPMAPartitionCustomData(partition.DistinguishedName, strLDAPMAString);
		return lDAPMAPartitionCustomData.Serialize();
	}

	internal override void AddAttributeFlows(MVConfiguration mvConfiguration, DSML dsmlMASchema, List<string> attributeInclusions)
	{
		bool isLDAP = true;
		ProfileTypePropertyManager profileTypeProperties = base.Parent.ProfilePropertyManager.GetProfileTypeProperties(ProfileType.User);
		string objectClassFromProfileType = UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.User, inMetaverse: false, originalMaConfiguration);
		string objectClassFromProfileType2 = UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.User, inMetaverse: true, originalMaConfiguration);
		DSMLObject dsmlObject = dsmlMASchema.FindObjectDefinition(objectClassFromProfileType);
		mvConfiguration.AddIntrinsicPropertyMapping("dn", "distinguishedName", objectClassFromProfileType, objectClassFromProfileType2, ((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
		if (!DSML.DSMLObjectContainsAttribute(dsmlMASchema, dsmlObject, UserIDAttribute))
		{
			UserIDAttribute = "uid";
		}
		UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, profileTypeProperties.GetPropertyByName("UserName"), "sAMAccountName", UserIDAttribute, usePropertyNameAsCDAttributeName: false, import: false, export: true, isLDAP, isOOB: true, dsmlMASchema);
		if (!spsClaimProviderTypeValue.Equals(ClaimsProviderConstants.Windows))
		{
			UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, profileTypeProperties.GetPropertyByName("SPS-ClaimID"), "SPS-ClaimID", UserIDAttribute, usePropertyNameAsCDAttributeName: false, import: false, export: true, isLDAP, isOOB: true, dsmlMASchema);
		}
		AddCommonUserPropertiesAttributeFlows(profileTypeProperties, mvConfiguration, dsmlObject, dsmlMASchema, attributeInclusions, fisLDAP: true, fProxyAddressesAvailable: false);
		AddClaimFlows(profileTypeProperties, mvConfiguration, attributeInclusions);
		if (DSML.DSMLObjectContainsAttribute(dsmlMASchema, dsmlObject, "msDS-SourceObjectDN"))
		{
			UserProfileConfigManager.CreateAttributeMapping(mvConfiguration, originalMaConfiguration, attributeInclusions, profileTypeProperties.GetPropertyByName("SPS-SourceObjectDN"), "msDS-SourceObjectDN", usePropertyNameAsCDAttributeName: false, import: false, export: true, isLDAP, isOOB: true, dsmlMASchema);
		}
	}

	internal override void AddJoinsAndProjections(DSML dsmlMASchema)
	{
		string objectClassFromProfileType = UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.User, inMetaverse: false, originalMaConfiguration);
		string objectClassFromProfileType2 = UserProfileConfigManager.GetObjectClassFromProfileType(ProfileType.User, inMetaverse: true, originalMaConfiguration);
		originalMaConfiguration.AddProjection(objectClassFromProfileType, objectClassFromProfileType2, fScripted: false);
	}
}

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an enumeration of data source types that can be represented as <see cref="T:Microsoft.Office.Server.UserProfiles.Connection" /> objects.</summary>
public enum ConnectionType
{
	/// <summary>Specifies the Active Directory data source.</summary>
	ActiveDirectory = 1,
	ActiveDirectoryLogon = 2,
	ActiveDirectoryResource = 3,
	/// <summary>Specifies the Microsoft Business Connectivity Services (BCS) data source. This type of data source is represented as a <see cref="T:Microsoft.Office.Server.UserProfiles.BusinessDataCatalogConnection" /> object.</summary>
	BusinessDataCatalog = 4,
	/// <summary>Specifies the Lightweight Directory Access Protocol (LDAP) eDirectory data source.</summary>
	LdapEdirectory = 5,
	/// <summary>Specifies the LDAP IBM Directory data source.</summary>
	LdapIBMDirectoryServer = 6,
	/// <summary>Specifies the LDAP iPlanet data source.</summary>
	LdapIPlanet = 7,
	ActiveDirectoryImport = 8,
	/// <summary>Specifies the Microsoft SharePoint Server 2010 data source.</summary>
	Moss = 100
}

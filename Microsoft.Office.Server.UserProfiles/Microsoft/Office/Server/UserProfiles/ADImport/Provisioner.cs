using System;
using System.DirectoryServices.Protocols;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal class Provisioner
{
	internal LdapConnection LdapConnection;

	internal Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration ServerConfig;

	internal virtual Microsoft.Office.Server.UserProfiles.ADImport.ItemInfo Item { get; set; }

	internal Provisioner(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, LdapConnection ldapConnection, bool isProfileMultiTenant)
	{
		ServerConfig = serverConfig;
		LdapConnection = ldapConnection;
		Item = new Microsoft.Office.Server.UserProfiles.ADImport.ItemInfo(serverConfig, isProfileMultiTenant);
	}

	internal static Microsoft.Office.Server.UserProfiles.ADImport.Provisioner CreateProvisioner(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, LdapConnection ldapConnection, SearchResultEntry entry, bool isProfileMultiTenant)
	{
		if (entry == null || entry.Attributes == null)
		{
			throw new ArgumentNullException("entry");
		}
		if (ldapConnection == null)
		{
			throw new ArgumentNullException("ldapConnection");
		}
		ULS.SendTraceTag(1083338u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "CreateProvisioner: Creating schema-neutral provisioner for entry with distinguishedName '{0}'.", entry.DistinguishedName);
		Microsoft.Office.Server.UserProfiles.ADImport.Provisioner provisioner = new Microsoft.Office.Server.UserProfiles.ADImport.Provisioner(serverConfig, ldapConnection, isProfileMultiTenant);
		provisioner.Item.SetEntry(serverConfig, entry);
		return provisioner;
	}
}

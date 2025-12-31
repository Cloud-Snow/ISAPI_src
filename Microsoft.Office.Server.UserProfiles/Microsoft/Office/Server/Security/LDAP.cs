using System.DirectoryServices;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles;

namespace Microsoft.Office.Server.Security;

internal static class LDAP
{
	private const int _DEFAULT_LDAP_PORT = 389;

	public static AuthenticationTypes GetDSAuth(bool useSSL)
	{
		AuthenticationTypes authenticationTypes = AuthenticationTypes.ReadonlyServer | AuthenticationTypes.FastBind | AuthenticationTypes.ServerBind;
		if (useSSL)
		{
			authenticationTypes |= AuthenticationTypes.Encryption;
		}
		return authenticationTypes;
	}

	[DirectoryServicesPermission(SecurityAction.Demand, Unrestricted = true)]
	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	public static DirectoryEntry GetDirectoryEntry(string server, int port, string pathDN, bool useSSL, string username, string password)
	{
		return new DirectoryEntry(Microsoft.Office.Server.UserProfiles.DS.GetLDAPURL(server, port, pathDN), username, password, GetDSAuth(useSSL));
	}

	[DirectoryServicesPermission(SecurityAction.Demand, Unrestricted = true)]
	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	public static bool FindOneObject(DirectoryEntry searchRoot, string filter, SearchScope scope, string[] propertiesToLoad, out ResultPropertyCollection entryProperties)
	{
		SearchResult searchResult = null;
		entryProperties = null;
		using DirectorySearcher directorySearcher = new DirectorySearcher(searchRoot, filter);
		directorySearcher.SearchScope = scope;
		directorySearcher.PropertiesToLoad.AddRange(propertiesToLoad);
		if ((searchResult = directorySearcher.FindOne()) != null)
		{
			entryProperties = searchResult.Properties;
			return true;
		}
		return false;
	}
}

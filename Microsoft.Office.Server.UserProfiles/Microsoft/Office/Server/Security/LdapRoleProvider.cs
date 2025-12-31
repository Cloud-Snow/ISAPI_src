using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.DirectoryServices;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using System.Web;
using System.Web.Caching;
using System.Web.Security;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Security;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class LdapRoleProvider : RoleProvider
{
	internal class LdapRoleProviderCache
	{
		private string[] m_roleNames;

		internal string[] RoleNames => m_roleNames;

		internal LdapRoleProviderCache(string[] roleNames)
		{
			m_roleNames = roleNames;
		}
	}

	private const int _SEARCH_TIME_LIMIT = 30;

	private const string _RolesCacheKey = "__LDAPROLEPROVIDER__";

	private const string _PARAM_Server = "server";

	private const string _PARAM_Port = "port";

	private const string _PARAM_UseSSL = "useSSL";

	private const string _PARAM_GroupContainer = "groupContainer";

	private const string _PARAM_GroupNameAttribute = "groupNameAttribute";

	private const string _PARAM_GroupNameAlternateSearchAttribute = "groupNameAlternateSearchAttribute";

	private const string _PARAM_GroupMemberAttribute = "groupMemberAttribute";

	private const string _PARAM_UserNameAttribute = "userNameAttribute";

	private const string _PARAM_UserFilter = "userFilter";

	private const string _PARAM_UserContainer = "userContainer";

	private const string _PARAM_DNAttribute = "dnAttribute";

	private const string _PARAM_UseDNAttribute = "useUserDNAttribute";

	private const string _PARAM_GroupFilter = "groupFilter";

	private const string _PARAM_Scope = "scope";

	private const string _PARAM_CacheDurationInMinutes = "cacheDurationInMinutes";

	private const string _PARAM_ConnectionUsername = "connectionUsername";

	private const string _PARAM_ConnectionPassword = "connectionPassword";

	private const string _LDAPPropDescription = "description";

	private string _Name = string.Empty;

	private string _LDAPServer = string.Empty;

	private int _LDAPPort = 389;

	private bool _LDAPUseSSL;

	private bool _LDAPUseDNAttribute = true;

	private string _LDAPGroupContainer = string.Empty;

	private string _LDAPGroupNameAttribute = "cn";

	private string _LDAPGroupNameAlternateSearchAttribute = string.Empty;

	private string _LDAPGroupMemberAttribute = "uniquemember";

	private string _LDAPUserNameAttribute = "uid";

	private string _LDAPUserContainer = string.Empty;

	private string _LDAPDNAttribute = "entrydn";

	private string _LDAPGroupFilter = "(&(objectClass=groupofuniquenames))";

	private string _LDAPUserFilter = "(&(objectClass=InetOrgPerson))";

	private SearchScope _LDAPGroupSearchScope = SearchScope.OneLevel;

	private int _LDAPCacheDurationInMinutes = 30;

	private string _LDAPConnectionUsername;

	private SecureString _LDAPConnectionPassword;

	private string[] _LDAPGroupPropertiesToLoad;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override string Name => _Name;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override string ApplicationName
	{
		get
		{
			return _Name;
		}
		set
		{
			_Name = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public LdapRoleProvider()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="config"></param>
	public override void Initialize(string name, NameValueCollection config)
	{
		_Name = name;
		if (config == null)
		{
			throw new ArgumentNullException("config");
		}
		try
		{
			if (config["server"] != null)
			{
				_LDAPServer = config["server"];
			}
			if (config["port"] != null)
			{
				_LDAPPort = Convert.ToInt32(config["port"], CultureInfo.InvariantCulture);
			}
			if (config["useSSL"] != null)
			{
				_LDAPUseSSL = Convert.ToBoolean(config["useSSL"], CultureInfo.InvariantCulture);
			}
			if (config["groupContainer"] != null)
			{
				_LDAPGroupContainer = config["groupContainer"];
			}
			if (config["groupNameAttribute"] != null)
			{
				_LDAPGroupNameAttribute = config["groupNameAttribute"];
			}
			if (config["groupNameAlternateSearchAttribute"] != null)
			{
				_LDAPGroupNameAlternateSearchAttribute = config["groupNameAlternateSearchAttribute"];
			}
			if (config["groupMemberAttribute"] != null)
			{
				_LDAPGroupMemberAttribute = config["groupMemberAttribute"];
			}
			if (config["userNameAttribute"] != null)
			{
				_LDAPUserNameAttribute = config["userNameAttribute"];
			}
			if (config["userFilter"] != null)
			{
				_LDAPUserFilter = config["userFilter"];
			}
			if (config["userContainer"] != null)
			{
				_LDAPUserContainer = config["userContainer"];
			}
			if (config["dnAttribute"] != null)
			{
				_LDAPDNAttribute = config["dnAttribute"];
			}
			if (config["groupFilter"] != null)
			{
				_LDAPGroupFilter = config["groupFilter"];
			}
			if (config["scope"] != null)
			{
				_LDAPGroupSearchScope = (SearchScope)Enum.Parse(typeof(SearchScope), config["scope"]);
			}
			if (string.IsNullOrEmpty(_LDAPUserContainer))
			{
				_LDAPUserContainer = _LDAPGroupContainer;
			}
			if (config["useUserDNAttribute"] != null)
			{
				_LDAPUseDNAttribute = Convert.ToBoolean(config["useUserDNAttribute"], CultureInfo.InvariantCulture);
			}
			if (config["cacheDurationInMinutes"] != null)
			{
				_LDAPCacheDurationInMinutes = Convert.ToInt32(config["cacheDurationInMinutes"], CultureInfo.InvariantCulture);
			}
			if (config["connectionUsername"] != null)
			{
				_LDAPConnectionUsername = config["connectionUsername"];
			}
			if (config["connectionPassword"] != null)
			{
				_LDAPConnectionPassword = SPSecureString.FromString(config["connectionPassword"]);
			}
			_LDAPGroupPropertiesToLoad = new string[1] { _LDAPGroupNameAttribute };
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869375347u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "LdapRoleProvider.Initialize() exception: {0}." + ex);
			throw new LdapProviderException(SPResource.GetString("LDAPProviderGeneralFailure"));
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="roleName"></param>
	public override bool RoleExists(string roleName)
	{
		ResultPropertyCollection entryProperties = null;
		DirectoryEntry directoryEntry = null;
		bool flag = false;
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				directoryEntry = Microsoft.Office.Server.Security.LDAP.GetDirectoryEntry(_LDAPServer, _LDAPPort, _LDAPGroupContainer, _LDAPUseSSL, _LDAPConnectionUsername, SPSecureString.ToString(_LDAPConnectionPassword));
				string text = null;
				text = ((!string.IsNullOrEmpty(_LDAPGroupNameAlternateSearchAttribute)) ? string.Format(CultureInfo.InvariantCulture, "(&({0})(|({1}={3})({2}={3})))", _LDAPGroupFilter, Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(_LDAPGroupNameAttribute), Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(_LDAPGroupNameAlternateSearchAttribute), Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(roleName)) : string.Format(CultureInfo.InvariantCulture, "(&({0})({1}={2}))", new object[3]
				{
					_LDAPGroupFilter,
					Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(_LDAPGroupNameAttribute),
					Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(roleName)
				}));
				return Microsoft.Office.Server.Security.LDAP.FindOneObject(directoryEntry, text, _LDAPGroupSearchScope, _LDAPGroupPropertiesToLoad, out entryProperties) && entryProperties != null;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869375348u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "LdapRoleProvider.RoleExists() exception: {0}." + ex);
			throw new LdapProviderException(SPResource.GetString("LDAPProviderGeneralFailure"));
		}
		finally
		{
			directoryEntry?.Close();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="username"></param>
	public override string[] GetRolesForUser(string username)
	{
		string[] array = null;
		string key = "__LDAPROLEPROVIDER__" + Name + "_" + username;
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			LdapRoleProviderCache ldapRoleProviderCache = (LdapRoleProviderCache)current.Cache.Get(key);
			if (ldapRoleProviderCache != null)
			{
				return ldapRoleProviderCache.RoleNames;
			}
		}
		array = GetRolesForUserFromLDAP(username);
		current?.Cache.Insert(key, new LdapRoleProviderCache(array), null, DateTime.Now.AddMinutes(_LDAPCacheDurationInMinutes), Cache.NoSlidingExpiration);
		return array;
	}

	private string[] GetRolesForUserFromLDAP(string username)
	{
		DirectoryEntry directoryEntry = null;
		DirectoryEntry directoryEntry2 = null;
		List<string> userRoles = new List<string>(20);
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				directoryEntry = Microsoft.Office.Server.Security.LDAP.GetDirectoryEntry(_LDAPServer, _LDAPPort, _LDAPGroupContainer, _LDAPUseSSL, _LDAPConnectionUsername, SPSecureString.ToString(_LDAPConnectionPassword));
				directoryEntry2 = Microsoft.Office.Server.Security.LDAP.GetDirectoryEntry(_LDAPServer, _LDAPPort, _LDAPUserContainer, _LDAPUseSSL, _LDAPConnectionUsername, SPSecureString.ToString(_LDAPConnectionPassword));
				if (_LDAPUseDNAttribute)
				{
					string objectAttributeBySearchProperty = GetObjectAttributeBySearchProperty(directoryEntry2, username, _LDAPUserNameAttribute, _LDAPDNAttribute);
					GetRolesFor(objectAttributeBySearchProperty, directoryEntry, null, ref userRoles);
				}
				else
				{
					using Microsoft.Office.Server.Security.LdapDistinguishedNameManager ldapDistinguishedNameManager = new Microsoft.Office.Server.Security.LdapDistinguishedNameManager(_LDAPServer, _LDAPPort, _LDAPUseSSL, _LDAPUserContainer, _LDAPConnectionUsername, SPSecureString.ToString(_LDAPConnectionPassword), _LDAPGroupSearchScope);
					string uniqueUserFilter = string.Format(CultureInfo.InvariantCulture, "(&({0})({1}={2}))", new object[3]
					{
						_LDAPUserFilter,
						Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(_LDAPUserNameAttribute),
						Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(username)
					});
					string distinguishedName = ldapDistinguishedNameManager.GetDistinguishedName(uniqueUserFilter);
					GetRolesFor(distinguishedName, directoryEntry, ldapDistinguishedNameManager, ref userRoles);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869375349u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "LdapRoleProvider.GetRolesForUser() exception: {0}." + ex);
			throw new LdapProviderException(SPResource.GetString("LDAPProviderGeneralFailure"));
		}
		finally
		{
			directoryEntry?.Close();
			directoryEntry2?.Close();
		}
		return userRoles.ToArray();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="username"></param>
	/// <param name="roleName"></param>
	public override bool IsUserInRole(string username, string roleName)
	{
		throw new NotImplementedException();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="roleName"></param>
	public override void CreateRole(string roleName)
	{
		throw new NotImplementedException();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="roleName"></param>
	/// <param name="throwOnPopulatedRole"></param>
	public override bool DeleteRole(string roleName, bool throwOnPopulatedRole)
	{
		throw new NotImplementedException();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="usernames">.
	/// </param>
	/// <param name="roleNames"></param>
	public override void AddUsersToRoles(string[] usernames, string[] roleNames)
	{
		throw new NotImplementedException();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="usernames"></param>
	/// <param name="roleNames"></param>
	public override void RemoveUsersFromRoles(string[] usernames, string[] roleNames)
	{
		throw new NotImplementedException();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="roleName"></param>
	public override string[] GetUsersInRole(string roleName)
	{
		DirectoryEntry directoryEntry = null;
		DirectoryEntry directoryEntry2 = null;
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				directoryEntry = Microsoft.Office.Server.Security.LDAP.GetDirectoryEntry(_LDAPServer, _LDAPPort, _LDAPGroupContainer, _LDAPUseSSL, _LDAPConnectionUsername, SPSecureString.ToString(_LDAPConnectionPassword));
				directoryEntry2 = Microsoft.Office.Server.Security.LDAP.GetDirectoryEntry(_LDAPServer, _LDAPPort, _LDAPUserContainer, _LDAPUseSSL, _LDAPConnectionUsername, SPSecureString.ToString(_LDAPConnectionPassword));
				Hashtable hashtable = new Hashtable(StringComparer.OrdinalIgnoreCase);
				Hashtable groupsTraversed = new Hashtable(StringComparer.OrdinalIgnoreCase);
				if (!GetUsersInRoleRecursive(roleName, hashtable, groupsTraversed, directoryEntry, directoryEntry2))
				{
					throw new LdapProviderException(SPResource.GetString("LDAPProviderGeneralFailure"));
				}
				return (string[])new ArrayList(hashtable.Keys).ToArray(typeof(string));
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869375350u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "LdapRoleProvider.GetUsersInRole() exception: {0}." + ex);
			throw new LdapProviderException(SPResource.GetString("LDAPProviderGeneralFailure"), ex);
		}
		finally
		{
			directoryEntry?.Close();
			directoryEntry2?.Close();
		}
	}

	[DirectoryServicesPermission(SecurityAction.Demand, Unrestricted = true)]
	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	private bool GetUsersInRoleRecursive(string roleName, Hashtable usersInRole, Hashtable groupsTraversed, DirectoryEntry groupContainer, DirectoryEntry userContainer)
	{
		ResultPropertyCollection entryProperties = null;
		try
		{
			string text = null;
			text = ((!string.IsNullOrEmpty(_LDAPGroupNameAlternateSearchAttribute)) ? string.Format(CultureInfo.InvariantCulture, "(&({0})(|({1}={3})({2}={3})))", _LDAPGroupFilter, Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(_LDAPGroupNameAttribute), Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(_LDAPGroupNameAlternateSearchAttribute), Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(roleName)) : string.Format(CultureInfo.InvariantCulture, "(&({0})({1}={2}))", new object[3]
			{
				_LDAPGroupFilter,
				Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(_LDAPGroupNameAttribute),
				Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(roleName)
			}));
			string[] propertiesToLoad = new string[1] { _LDAPGroupMemberAttribute };
			if (!Microsoft.Office.Server.Security.LDAP.FindOneObject(groupContainer, text, _LDAPGroupSearchScope, propertiesToLoad, out entryProperties))
			{
				ULS.SendTraceTag(1869375351u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "LdapRoleProvider.GetUsersInRole() role does not exist: {0}." + roleName);
				return false;
			}
			if (entryProperties != null)
			{
				ResultPropertyValueCollection resultPropertyValueCollection = entryProperties[_LDAPGroupMemberAttribute];
				foreach (string item in resultPropertyValueCollection)
				{
					if (string.IsNullOrEmpty(item))
					{
						continue;
					}
					using DirectoryEntry directoryEntry = Microsoft.Office.Server.Security.LDAP.GetDirectoryEntry(_LDAPServer, _LDAPPort, item, _LDAPUseSSL, _LDAPConnectionUsername, SPSecureString.ToString(_LDAPConnectionPassword));
					string text3 = directoryEntry.Properties[_LDAPUserNameAttribute].Value as string;
					if (!string.IsNullOrEmpty(text3) && !usersInRole.ContainsKey(text3))
					{
						usersInRole.Add(text3, null);
					}
					string text4 = directoryEntry.Properties[_LDAPGroupNameAttribute].Value as string;
					if (!string.IsNullOrEmpty(text4) && !groupsTraversed.ContainsKey(text4))
					{
						groupsTraversed.Add(text4, null);
						GetUsersInRoleRecursive(text4, usersInRole, groupsTraversed, groupContainer, userContainer);
					}
				}
			}
			return true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869375352u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "LdapRoleProvider.GetUsersInRole() exception: {0}." + ex);
			return false;
		}
		finally
		{
			groupContainer?.Close();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override string[] GetAllRoles()
	{
		throw new NotImplementedException();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="roleName"></param>
	/// <param name="usernameToMatch"></param>
	public override string[] FindUsersInRole(string roleName, string usernameToMatch)
	{
		throw new NotImplementedException();
	}

	[DirectoryServicesPermission(SecurityAction.Demand, Unrestricted = true)]
	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	private string GetObjectAttributeBySearchProperty(DirectoryEntry container, string searchValue, string searchProperty, string returnAttribute)
	{
		ResultPropertyCollection entryProperties = null;
		string result = null;
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				string filter = string.Format(CultureInfo.InvariantCulture, "(&({0}={1}))", new object[2]
				{
					Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(searchProperty),
					Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(searchValue)
				});
				if (Microsoft.Office.Server.Security.LDAP.FindOneObject(container, filter, _LDAPGroupSearchScope, new string[1] { returnAttribute }, out entryProperties) && entryProperties != null)
				{
					result = Microsoft.Office.Server.Security.SPLDAP.GetStringProp(entryProperties, returnAttribute);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869375353u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "LdapRoleProvider.GetObjectAttributeBySearchProperty() exception: {0}." + ex);
			throw new LdapProviderException(SPResource.GetString("LDAPProviderGeneralFailure"));
		}
		return result;
	}

	[DirectoryServicesPermission(SecurityAction.Demand, Unrestricted = true)]
	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	private void GetRolesFor(string userOrGroupDN, DirectoryEntry groupContainer, Microsoft.Office.Server.Security.LdapDistinguishedNameManager ldapDnManager, ref List<string> userRoles)
	{
		if (string.IsNullOrEmpty(userOrGroupDN))
		{
			return;
		}
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				string filter = string.Format(CultureInfo.InvariantCulture, "(&({0})({1}={2}))", new object[3]
				{
					_LDAPGroupFilter,
					Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(_LDAPGroupMemberAttribute),
					Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(userOrGroupDN)
				});
				using DirectorySearcher directorySearcher = new DirectorySearcher(groupContainer, filter);
				directorySearcher.PropertiesToLoad.Add(_LDAPDNAttribute);
				directorySearcher.PropertiesToLoad.Add(_LDAPGroupNameAttribute);
				directorySearcher.SearchScope = _LDAPGroupSearchScope;
				directorySearcher.ServerTimeLimit = TimeSpan.FromSeconds(30.0);
				using SearchResultCollection searchResultCollection = directorySearcher.FindAll();
				foreach (SearchResult item in searchResultCollection)
				{
					string roleName = (string)item.Properties[_LDAPGroupNameAttribute][0];
					string userOrGroupDN2 = null;
					if (ldapDnManager != null)
					{
						filter = string.Format(CultureInfo.InvariantCulture, "(&({0})({1}={2}))", new object[3]
						{
							_LDAPGroupFilter,
							Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(_LDAPGroupNameAttribute),
							Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(roleName)
						});
						userOrGroupDN2 = ldapDnManager.GetDistinguishedName(filter);
					}
					else
					{
						ResultPropertyValueCollection resultPropertyValueCollection = item.Properties[_LDAPDNAttribute];
						if (resultPropertyValueCollection != null && 1 == resultPropertyValueCollection.Count)
						{
							userOrGroupDN2 = (string)resultPropertyValueCollection[0];
						}
					}
					if (!userRoles.Exists((string s) => s == roleName))
					{
						userRoles.Add(roleName);
						GetRolesFor(userOrGroupDN2, groupContainer, ldapDnManager, ref userRoles);
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869375354u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "LdapRoleProvider.GetRolesFor() exception: {0}." + ex);
		}
	}
}

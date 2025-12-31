using System;
using System.Collections.Specialized;
using System.DirectoryServices;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.Security;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Security;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class LdapMembershipProvider : MembershipProvider
{
	private const int _PAGESIZE_NOPAGING = int.MaxValue;

	private const int _SEARCH_TIME_LIMIT = 15;

	private const string _PARAM_Server = "server";

	private const string _PARAM_Port = "port";

	private const string _PARAM_UseSSL = "useSSL";

	private const string _PARAM_UserDNAttribute = "userDNAttribute";

	private const string _PARAM_UseDNAttribute = "useDNAttribute";

	private const string _PARAM_UserNameAttribute = "userNameAttribute";

	private const string _PARAM_UserContainer = "userContainer";

	private const string _PARAM_UserFilter = "userFilter";

	private const string _PARAM_Scope = "scope";

	private const string _PARAM_ConnectionUsername = "connectionUsername";

	private const string _PARAM_ConnectionPassword = "connectionPassword";

	private const string _PARAM_OtherRequiredUserAttributes = "otherRequiredUserAttributes";

	private const string _PARAM_UserObjectClass = "userObjectClass";

	private const string _LDAPPropEMail = "mail";

	private const string _LDAPPropComment = "cn";

	private const string _LDAPPropFullPath = "ADsPath";

	private string _Name = string.Empty;

	private string _LDAPServer = string.Empty;

	private int _LDAPPort = 389;

	private bool _LDAPUseSSL;

	private bool _LDAPUseDNAttribute = true;

	private string _LDAPUserContainer = string.Empty;

	private string _LDAPUserDNAttribute = "entrydn";

	private string _LDAPUserNameAttribute = "uid";

	private string _LDAPUserFilter = "(&(objectClass=InetOrgPerson))";

	private SearchScope _LDAPUserSearchScope = SearchScope.OneLevel;

	private string _LDAPConnectionUsername;

	private string _LDAPConnectionPassword;

	private string _LDAPUserObjectClass = "InetOrgPerson";

	private string[] _LDAPOtherRequiredUserAttributes = new string[2] { "sn", "givenname" };

	private string[] _LDAPUserPropertiesToLoad;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override string Name => _Name;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override bool RequiresQuestionAndAnswer => false;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override bool RequiresUniqueEmail => false;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override bool EnablePasswordRetrieval => false;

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
	public override bool EnablePasswordReset => false;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override int PasswordAttemptWindow
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override int MaxInvalidPasswordAttempts
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override int MinRequiredPasswordLength
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override int MinRequiredNonAlphanumericCharacters
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override string PasswordStrengthRegularExpression
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override MembershipPasswordFormat PasswordFormat
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public LdapMembershipProvider()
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
			if (config["userDNAttribute"] != null)
			{
				_LDAPUserDNAttribute = config["userDNAttribute"];
			}
			if (config["useDNAttribute"] != null)
			{
				_LDAPUseDNAttribute = Convert.ToBoolean(config["useDNAttribute"], CultureInfo.InvariantCulture);
			}
			if (config["userNameAttribute"] != null)
			{
				_LDAPUserNameAttribute = config["userNameAttribute"];
			}
			if (config["userContainer"] != null)
			{
				_LDAPUserContainer = config["userContainer"];
			}
			if (config["userObjectClass"] != null)
			{
				_LDAPUserObjectClass = config["userObjectClass"];
			}
			if (config["userFilter"] != null)
			{
				_LDAPUserFilter = config["userFilter"];
			}
			if (config["scope"] != null)
			{
				_LDAPUserSearchScope = (SearchScope)Enum.Parse(typeof(SearchScope), config["scope"]);
			}
			if (config["connectionUsername"] != null)
			{
				_LDAPConnectionUsername = config["connectionUsername"];
			}
			if (config["connectionPassword"] != null)
			{
				_LDAPConnectionPassword = config["connectionPassword"];
			}
			if (config["otherRequiredUserAttributes"] != null)
			{
				_LDAPOtherRequiredUserAttributes = config["otherRequiredUserAttributes"]?.Split(',');
			}
			_LDAPUserPropertiesToLoad = new string[4] { _LDAPUserDNAttribute, _LDAPUserNameAttribute, "mail", "cn" };
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1869375341u, ULSCat.msoulscat_OSRV_SharedServices, ex);
			throw new LdapProviderException(SPResource.GetString("LDAPProviderGeneralFailure"));
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="username"></param>
	/// <param name="password"></param>
	/// <param name="email"></param>
	/// <param name="passwordQuestion"></param>
	/// <param name="passwordAnswer"></param>
	/// <param name="isApproved"></param>
	/// <param name="providerUserKey"></param>
	/// <param name="status"></param>
	public override MembershipUser CreateUser(string username, string password, string email, string passwordQuestion, string passwordAnswer, bool isApproved, object providerUserKey, out MembershipCreateStatus status)
	{
		DirectoryEntry directoryEntry = null;
		MembershipUser membershipUser = null;
		DirectoryEntry directoryEntry2 = null;
		status = MembershipCreateStatus.UserRejected;
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				directoryEntry = Microsoft.Office.Server.Security.LDAP.GetDirectoryEntry(_LDAPServer, _LDAPPort, _LDAPUserContainer, _LDAPUseSSL, _LDAPConnectionUsername, _LDAPConnectionPassword);
				membershipUser = GetUser(username, userIsOnline: true);
				if (membershipUser != null)
				{
					status = MembershipCreateStatus.DuplicateUserName;
					return null;
				}
				string text = string.Format(CultureInfo.InvariantCulture, "{0}={1}", new object[2] { _LDAPUserNameAttribute, username });
				directoryEntry2 = directoryEntry.Children.Add(text, _LDAPUserObjectClass);
				directoryEntry2.Properties["mail"].Value = ((email == null) ? string.Empty : email);
				string[] lDAPOtherRequiredUserAttributes = _LDAPOtherRequiredUserAttributes;
				foreach (string propertyName in lDAPOtherRequiredUserAttributes)
				{
					directoryEntry2.Properties[propertyName].Value = username;
				}
				directoryEntry2.CommitChanges();
				directoryEntry2.Invoke("SetPassword", password);
				string providerUserKey2 = null;
				if (_LDAPUseDNAttribute)
				{
					providerUserKey2 = (string)directoryEntry2.Properties[_LDAPUserDNAttribute].Value;
				}
				else
				{
					using Microsoft.Office.Server.Security.LdapDistinguishedNameManager ldapDistinguishedNameManager = new Microsoft.Office.Server.Security.LdapDistinguishedNameManager(_LDAPServer, _LDAPPort, _LDAPUseSSL, _LDAPUserContainer, _LDAPConnectionUsername, _LDAPConnectionPassword, _LDAPUserSearchScope);
					providerUserKey2 = ldapDistinguishedNameManager.GetDistinguishedName(text);
				}
				status = MembershipCreateStatus.Success;
				return new MembershipUser(Name, username, providerUserKey2, email, "", "", isApproved: true, isLockedOut: false, DateTime.MinValue, DateTime.Now, DateTime.Now, DateTime.MinValue, DateTime.MinValue);
			}
		}
		catch (Exception ex)
		{
			status = MembershipCreateStatus.ProviderError;
			ULS.SendExceptionTag(1869375342u, ULSCat.msoulscat_OSRV_SharedServices, ex);
			return null;
		}
		finally
		{
			directoryEntry2?.Close();
			directoryEntry?.Close();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="deleteAllRelatedData"></param>
	public override bool DeleteUser(string name, bool deleteAllRelatedData)
	{
		ResultPropertyCollection entryProperties = null;
		DirectoryEntry directoryEntry = null;
		DirectoryEntry directoryEntry2 = null;
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				directoryEntry = Microsoft.Office.Server.Security.LDAP.GetDirectoryEntry(_LDAPServer, _LDAPPort, _LDAPUserContainer, _LDAPUseSSL, _LDAPConnectionUsername, _LDAPConnectionPassword);
				string filter = string.Format(CultureInfo.InvariantCulture, "(&({0})({1}={2}))", new object[3]
				{
					_LDAPUserFilter,
					Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(_LDAPUserNameAttribute),
					Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(name)
				});
				if (Microsoft.Office.Server.Security.LDAP.FindOneObject(directoryEntry, filter, _LDAPUserSearchScope, _LDAPUserPropertiesToLoad, out entryProperties) && entryProperties != null)
				{
					directoryEntry2 = new DirectoryEntry(Microsoft.Office.Server.Security.SPLDAP.GetStringProp(entryProperties, "ADsPath"));
				}
				if (directoryEntry2 == null)
				{
					return false;
				}
				directoryEntry2.Parent.Children.Remove(directoryEntry2);
				return true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1869375343u, ULSCat.msoulscat_OSRV_SharedServices, ex);
			throw new LdapProviderException(SPResource.GetString("LDAPProviderUserDeleteFailure", name));
		}
		finally
		{
			directoryEntry2?.Close();
			directoryEntry?.Close();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="userId"></param>
	/// <param name="userIsOnline"></param>
	public override MembershipUser GetUser(object userId, bool userIsOnline)
	{
		string valueToMatch = userId as string;
		return GetUser(valueToMatch, _LDAPUserDNAttribute);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="userIsOnline"></param>
	public override MembershipUser GetUser(string name, bool userIsOnline)
	{
		return GetUser(name, _LDAPUserNameAttribute);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="email"></param>
	public override string GetUserNameByEmail(string email)
	{
		return GetUserAttributeBySearchProperty(email, "mail", _LDAPUserNameAttribute);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="password"></param>
	public override bool ValidateUser(string name, string password)
	{
		DirectoryEntry directoryEntry = null;
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				string text = null;
				if (_LDAPUseDNAttribute)
				{
					text = GetUserAttributeBySearchProperty(name, _LDAPUserNameAttribute, _LDAPUserDNAttribute);
				}
				else
				{
					using Microsoft.Office.Server.Security.LdapDistinguishedNameManager ldapDistinguishedNameManager = new Microsoft.Office.Server.Security.LdapDistinguishedNameManager(_LDAPServer, _LDAPPort, _LDAPUseSSL, _LDAPUserContainer, _LDAPConnectionUsername, _LDAPConnectionPassword, _LDAPUserSearchScope);
					string uniqueUserFilter = string.Format(CultureInfo.InvariantCulture, "(&({0})({1}={2}))", new object[3]
					{
						_LDAPUserFilter,
						Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(_LDAPUserNameAttribute),
						Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(name)
					});
					text = ldapDistinguishedNameManager.GetDistinguishedName(uniqueUserFilter);
				}
				if (text != null && text.Length > 0 && password != null && password.Length > 0)
				{
					string lDAPURL = Microsoft.Office.Server.UserProfiles.DS.GetLDAPURL(_LDAPServer, _LDAPPort, "RootDSE");
					directoryEntry = new DirectoryEntry(lDAPURL, text, password);
					directoryEntry.AuthenticationType = Microsoft.Office.Server.Security.LDAP.GetDSAuth(_LDAPUseSSL);
					_ = directoryEntry.NativeObject;
					return true;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1717646384u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.Verbose, ex.Message + ex.StackTrace.ToString());
		}
		finally
		{
			directoryEntry?.Close();
		}
		return false;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="emailToMatch"></param>
	/// <param name="pageIndex"></param>
	/// <param name="pageSize"></param>
	/// <param name="totalRecords"></param>
	public override MembershipUserCollection FindUsersByEmail(string emailToMatch, int pageIndex, int pageSize, out int totalRecords)
	{
		string empty = string.Empty;
		empty = ((emailToMatch != null && emailToMatch.Length != 0) ? string.Format(CultureInfo.InvariantCulture, "(&({0})({1}={2}))", new object[3]
		{
			_LDAPUserFilter,
			Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString("mail"),
			Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterStringAllowingWildChar(emailToMatch)
		}) : string.Format(CultureInfo.InvariantCulture, "(&({0})(!({1}=*)))", new object[2]
		{
			_LDAPUserFilter,
			Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString("mail")
		}));
		return FindUsers(empty, pageIndex, pageSize, out totalRecords);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="usernameToMatch"></param>
	/// <param name="pageIndex"></param>
	/// <param name="pageSize"></param>
	/// <param name="totalRecords"></param>
	public override MembershipUserCollection FindUsersByName(string usernameToMatch, int pageIndex, int pageSize, out int totalRecords)
	{
		if (usernameToMatch == null)
		{
			throw new ArgumentNullException("usernameToMatch");
		}
		if (usernameToMatch.Length == 0)
		{
			throw new ArgumentException(SPResource.GetString("LDAPProviderArgumentEmptyException", "usernameToMatch"));
		}
		string filter = string.Format(CultureInfo.InvariantCulture, "(&({0})({1}={2}))", new object[3]
		{
			_LDAPUserFilter,
			Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(_LDAPUserNameAttribute),
			Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterStringAllowingWildChar(usernameToMatch)
		});
		return FindUsers(filter, pageIndex, pageSize, out totalRecords);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="pageIndex"></param>
	/// <param name="pageSize"></param>
	/// <param name="totalRecords"></param>
	public override MembershipUserCollection GetAllUsers(int pageIndex, int pageSize, out int totalRecords)
	{
		return FindUsers(_LDAPUserFilter, pageIndex, pageSize, out totalRecords);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="userName"></param>
	public override bool UnlockUser(string userName)
	{
		throw new NotImplementedException();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="answer"></param>
	public override string ResetPassword(string name, string answer)
	{
		throw new NotImplementedException();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name">.
	/// </param>
	/// <param name="oldPwd">.
	/// </param>
	/// <param name="newPwd">.
	/// </param>
	public override bool ChangePassword(string name, string oldPwd, string newPwd)
	{
		throw new NotImplementedException();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="user"></param>
	public override void UpdateUser(MembershipUser user)
	{
		throw new NotImplementedException();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override int GetNumberOfUsersOnline()
	{
		throw new NotImplementedException();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="password">.
	/// </param>
	/// <param name="newPwdQuestion">.
	/// </param>
	/// <param name="newPwdAnswer">.
	/// </param>
	public override bool ChangePasswordQuestionAndAnswer(string name, string password, string newPwdQuestion, string newPwdAnswer)
	{
		throw new NotImplementedException();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="answer"></param>
	public override string GetPassword(string name, string answer)
	{
		throw new NotImplementedException();
	}

	private MembershipUserCollection FindUsers(string filter, int pageIndex, int pageSize, out int Count)
	{
		Count = 0;
		MembershipUserCollection membershipUserCollection = new MembershipUserCollection();
		checked
		{
			try
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					using DirectoryEntry searchRoot = Microsoft.Office.Server.Security.LDAP.GetDirectoryEntry(_LDAPServer, _LDAPPort, _LDAPUserContainer, _LDAPUseSSL, _LDAPConnectionUsername, _LDAPConnectionPassword);
					using DirectorySearcher directorySearcher = new DirectorySearcher(searchRoot, filter);
					directorySearcher.PropertiesToLoad.AddRange(_LDAPUserPropertiesToLoad);
					directorySearcher.SearchScope = _LDAPUserSearchScope;
					directorySearcher.ServerTimeLimit = TimeSpan.FromSeconds(15.0);
					using SearchResultCollection searchResultCollection = directorySearcher.FindAll();
					if (searchResultCollection != null)
					{
						Count = searchResultCollection.Count;
						if (pageSize == int.MaxValue)
						{
							pageSize = Count;
						}
						int num = pageIndex * pageSize;
						for (int i = num; i < num + pageSize && i < Count; i++)
						{
							ResultPropertyCollection properties = searchResultCollection[i].Properties;
							membershipUserCollection.Add(GetMembershipUser(properties));
						}
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(1869375344u, ULSCat.msoulscat_OSRV_SharedServices, ex);
				throw new LdapProviderException(SPResource.GetString("LDAPProviderGeneralFailure"));
			}
			return membershipUserCollection;
		}
	}

	private string GetUserAttributeBySearchProperty(string searchValue, string searchProperty, string returnAttribute)
	{
		ResultPropertyCollection entryProperties = null;
		DirectoryEntry directoryEntry = null;
		string result = null;
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				directoryEntry = Microsoft.Office.Server.Security.LDAP.GetDirectoryEntry(_LDAPServer, _LDAPPort, _LDAPUserContainer, _LDAPUseSSL, _LDAPConnectionUsername, _LDAPConnectionPassword);
				string empty = string.Empty;
				empty = ((searchValue != null && searchValue.Length != 0) ? string.Format(CultureInfo.InvariantCulture, "(&({0})({1}={2}))", new object[3]
				{
					_LDAPUserFilter,
					Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(searchProperty),
					Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(searchValue)
				}) : string.Format(CultureInfo.InvariantCulture, "(&({0})(!({1}=*)))", new object[2]
				{
					_LDAPUserFilter,
					Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(searchProperty)
				}));
				if (Microsoft.Office.Server.Security.LDAP.FindOneObject(directoryEntry, empty, _LDAPUserSearchScope, new string[1] { returnAttribute }, out entryProperties) && entryProperties != null)
				{
					result = Microsoft.Office.Server.Security.SPLDAP.GetStringProp(entryProperties, returnAttribute);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1869375345u, ULSCat.msoulscat_OSRV_SharedServices, ex);
			throw new LdapProviderException(SPResource.GetString("LDAPProviderGeneralFailure"));
		}
		finally
		{
			directoryEntry?.Close();
		}
		return result;
	}

	private MembershipUser GetUser(string valueToMatch, string propertyToMatch)
	{
		ResultPropertyCollection entryProperties = null;
		DirectoryEntry directoryEntry = null;
		MembershipUser result = null;
		if (valueToMatch == null)
		{
			return null;
		}
		valueToMatch = valueToMatch.Trim();
		if (string.IsNullOrEmpty(valueToMatch))
		{
			return null;
		}
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				directoryEntry = Microsoft.Office.Server.Security.LDAP.GetDirectoryEntry(_LDAPServer, _LDAPPort, _LDAPUserContainer, _LDAPUseSSL, _LDAPConnectionUsername, _LDAPConnectionPassword);
				string filter = string.Format(CultureInfo.InvariantCulture, "(&({0})({1}={2}))", new object[3]
				{
					_LDAPUserFilter,
					Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(propertyToMatch),
					Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(valueToMatch)
				});
				if (Microsoft.Office.Server.Security.LDAP.FindOneObject(directoryEntry, filter, _LDAPUserSearchScope, _LDAPUserPropertiesToLoad, out entryProperties) && entryProperties != null)
				{
					result = GetMembershipUser(entryProperties);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1869375346u, ULSCat.msoulscat_OSRV_SharedServices, ex);
			throw new LdapProviderException(SPResource.GetString("LDAPProviderGeneralFailure"));
		}
		finally
		{
			directoryEntry?.Close();
		}
		return result;
	}

	private MembershipUser GetMembershipUser(ResultPropertyCollection userPropertyCollection)
	{
		string stringProp = Microsoft.Office.Server.Security.SPLDAP.GetStringProp(userPropertyCollection, _LDAPUserNameAttribute);
		string providerUserKey = null;
		if (_LDAPUseDNAttribute)
		{
			providerUserKey = Microsoft.Office.Server.Security.SPLDAP.GetStringProp(userPropertyCollection, _LDAPUserDNAttribute);
		}
		else
		{
			using Microsoft.Office.Server.Security.LdapDistinguishedNameManager ldapDistinguishedNameManager = new Microsoft.Office.Server.Security.LdapDistinguishedNameManager(_LDAPServer, _LDAPPort, _LDAPUseSSL, _LDAPUserContainer, _LDAPConnectionUsername, _LDAPConnectionPassword, _LDAPUserSearchScope);
			string uniqueUserFilter = string.Format(CultureInfo.InvariantCulture, "(&({0})({1}={2}))", new object[3]
			{
				_LDAPUserFilter,
				Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(_LDAPUserNameAttribute),
				Microsoft.Office.Server.Security.SPLDAP.EncodeLDAPFilterString(stringProp)
			});
			providerUserKey = ldapDistinguishedNameManager.GetDistinguishedName(uniqueUserFilter);
		}
		return new MembershipUser(Name, stringProp, providerUserKey, Microsoft.Office.Server.Security.SPLDAP.GetStringProp(userPropertyCollection, "mail"), "", Microsoft.Office.Server.Security.SPLDAP.GetStringProp(userPropertyCollection, "cn"), isApproved: true, isLockedOut: false, DateTime.MinValue, DateTime.Now, DateTime.Now, DateTime.MinValue, DateTime.MinValue);
	}
}

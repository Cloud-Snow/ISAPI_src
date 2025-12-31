using System;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPProcessAccount
{
	private SecurityIdentifier m_Sid;

	private SecureString m_SecurePassword;

	private bool m_PasswordInManagedAccount;

	public static readonly SPProcessAccount LocalService = new SPProcessAccount(new SecurityIdentifier(WellKnownSidType.LocalServiceSid, null), null);

	public static readonly SPProcessAccount LocalSystem = new SPProcessAccount(new SecurityIdentifier(WellKnownSidType.LocalSystemSid, null), null);

	public static readonly SPProcessAccount NetworkService = new SPProcessAccount(new SecurityIdentifier(WellKnownSidType.NetworkServiceSid, null), null);

	public SecurityIdentifier SecurityIdentifier => m_Sid;

	internal IdentityType IdentityType => GetIdentityType(m_Sid);

	internal SPManagedAccount ManagedAccount => GetManagedAccountHelper(createIfMissing: false);

	internal bool IsDomainAccount
	{
		get
		{
			if (IdentityType.SpecificUser != IdentityType)
			{
				return false;
			}
			return !SPUserUtility.IsLocalAccount(SecurityIdentifier);
		}
	}

	internal SPProcessAccount(NTAccount ntAccount, SecureString password)
	{
		if (null == ntAccount)
		{
			throw new ArgumentNullException("ntAccount");
		}
		m_Sid = (SecurityIdentifier)ntAccount.Translate(typeof(SecurityIdentifier));
		m_SecurePassword = password;
	}

	internal SPProcessAccount(SecurityIdentifier sid, SecureString password)
	{
		if (null == sid)
		{
			throw new ArgumentNullException("sid");
		}
		m_Sid = sid;
		m_SecurePassword = password;
	}

	internal SPProcessAccount(string username, SecureString password)
	{
		SecurityIdentifier securityIdentifier = null;
		try
		{
			securityIdentifier = SPUserUtility.AccountNameToSid(username);
		}
		catch (IdentityNotMappedException innerEx)
		{
			throw new SPException(SPResource.GetString("UserCouldNotBeFound", username), innerEx);
		}
		m_Sid = securityIdentifier;
		m_SecurePassword = password;
	}

	internal SPProcessAccount(SPProcessIdentity processIdentity)
	{
		if (null == processIdentity)
		{
			throw new ArgumentNullException("processIdentity");
		}
		m_Sid = processIdentity.GetCurrentSecurityIdentifier();
		if (null != processIdentity.ManagedAccount)
		{
			m_PasswordInManagedAccount = true;
		}
	}

	internal SPProcessAccount(SPManagedAccount managedAccount)
	{
		if (null == managedAccount)
		{
			throw new ArgumentNullException("managedAccount");
		}
		m_Sid = managedAccount.Sid;
		m_PasswordInManagedAccount = true;
	}

	public void ValidateLogonAccount()
	{
		if (m_PasswordInManagedAccount)
		{
			ManagedAccount.Verify();
			return;
		}
		string username = LookupName();
		SPFarm.ValidateLogonAccount(ref username, m_SecurePassword);
	}

	public string LookupName()
	{
		if (null == m_Sid)
		{
			return null;
		}
		return SPUserUtility.SidToAccountName(m_Sid);
	}

	private SPManagedAccount GetManagedAccountHelper(bool createIfMissing)
	{
		if (IdentityType != IdentityType.SpecificUser)
		{
			return null;
		}
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			return null;
		}
		SPFarmManagedAccountCollection sPFarmManagedAccountCollection = new SPFarmManagedAccountCollection(local);
		if (createIfMissing)
		{
			bool alreadyExists;
			SPManagedAccount sPManagedAccount = sPFarmManagedAccountCollection.FindOrCreateAccount(m_Sid, out alreadyExists);
			if (!alreadyExists)
			{
				sPManagedAccount.SetPassword(m_SecurePassword);
			}
			return sPManagedAccount;
		}
		return sPFarmManagedAccountCollection[m_Sid];
	}

	internal SPManagedAccount FindOrCreateManagedAccount()
	{
		return GetManagedAccountHelper(createIfMissing: true);
	}

	public static SPProcessAccount LookupManagedAccount(SecurityIdentifier sid)
	{
		if (null == sid)
		{
			return null;
		}
		SPProcessAccount result = null;
		if (IdentityType.SpecificUser != GetIdentityType(sid))
		{
			result = new SPProcessAccount(sid, null);
		}
		else
		{
			SPFarm local = SPFarm.Local;
			if (null != local)
			{
				SPFarmManagedAccountCollection sPFarmManagedAccountCollection = new SPFarmManagedAccountCollection(local);
				SPManagedAccount sPManagedAccount = sPFarmManagedAccountCollection[sid];
				if (null != sPManagedAccount)
				{
					result = new SPProcessAccount(sPManagedAccount);
				}
			}
		}
		return result;
	}

	internal static IdentityType GetIdentityType(SecurityIdentifier sid)
	{
		if (null == sid)
		{
			throw new ArgumentNullException("sid");
		}
		if (sid.IsWellKnown(WellKnownSidType.NetworkServiceSid))
		{
			return IdentityType.NetworkService;
		}
		if (sid.IsWellKnown(WellKnownSidType.LocalServiceSid))
		{
			return IdentityType.LocalService;
		}
		if (sid.IsWellKnown(WellKnownSidType.LocalSystemSid))
		{
			return IdentityType.LocalSystem;
		}
		return IdentityType.SpecificUser;
	}

	public override string ToString()
	{
		if (null == m_Sid)
		{
			return string.Empty;
		}
		return m_Sid.ToString();
	}
}

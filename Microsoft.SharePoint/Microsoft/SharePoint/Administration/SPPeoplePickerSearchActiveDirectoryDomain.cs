using System.Security;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents an Active Directory domain forest that is searched by the People Picker control within the Windows SharePoint Services user interface.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SPPeoplePickerSearchActiveDirectoryDomain : SPAutoSerializingObject
{
	[Persisted]
	private string m_DomainName;

	[Persisted]
	private string m_ShortDomainName;

	[Persisted]
	private bool m_IsForest;

	[Persisted]
	private string m_LoginName;

	[Persisted]
	private byte[] m_EncryptedPassword;

	[Persisted]
	private string m_CustomFilter;

	private SecureString m_DecryptedPassword;

	/// <summary>Gets or sets the Domain Name System (DNS) name of the Active Directory domain or forest.</summary>
	/// <returns>A string that contains the DNS name of the domain or forest, such as exampledomain.com, but not the short domain name.</returns>
	public string DomainName
	{
		get
		{
			return m_DomainName;
		}
		set
		{
			m_DomainName = value;
		}
	}

	public string ShortDomainName
	{
		get
		{
			return m_ShortDomainName;
		}
		set
		{
			m_ShortDomainName = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the Active Directory domain is a forest.</summary>
	/// <returns>true if the domain is a forest; otherwise, false.</returns>
	public bool IsForest
	{
		get
		{
			return m_IsForest;
		}
		set
		{
			m_IsForest = value;
		}
	}

	/// <summary>Gets or sets a user name to use for searching the Active Directory domain forest.</summary>
	/// <returns>A string that contains the user name.</returns>
	public string LoginName
	{
		get
		{
			return m_LoginName;
		}
		set
		{
			m_LoginName = value;
		}
	}

	public string CustomFilter
	{
		get
		{
			return m_CustomFilter;
		}
		set
		{
			m_CustomFilter = value;
		}
	}

	private byte[] EncryptedPassword
	{
		get
		{
			return m_EncryptedPassword;
		}
		set
		{
			m_EncryptedPassword = value;
			m_DecryptedPassword = null;
		}
	}

	internal SecureString Password
	{
		get
		{
			byte[] encryptedPassword = EncryptedPassword;
			if (encryptedPassword == null)
			{
				return null;
			}
			SecureString secureString = m_DecryptedPassword;
			if (secureString == null)
			{
				secureString = (m_DecryptedPassword = SPCredentialManager.DecryptWithApplicationCredentialKey(encryptedPassword));
			}
			return secureString;
		}
	}

	/// <summary>Sets the password to use for searching the Active Directory domain forest.</summary>
	/// <param name="password">A System.Security.SecureString object that contains the password.</param>
	public void SetPassword(SecureString password)
	{
		if (password == null)
		{
			EncryptedPassword = null;
		}
		else
		{
			EncryptedPassword = SPCredentialManager.EncryptWithApplicationCredentialKey(password);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPPeoplePickerSearchActiveDirectoryDomain" /> class.</summary>
	public SPPeoplePickerSearchActiveDirectoryDomain()
	{
	}
}

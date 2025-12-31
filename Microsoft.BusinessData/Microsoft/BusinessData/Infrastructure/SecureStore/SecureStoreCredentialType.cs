namespace Microsoft.BusinessData.Infrastructure.SecureStore;

/// <summary>Represents the enumeration that contains the credential types.</summary>
public enum SecureStoreCredentialType
{
	/// <summary>Specifies a user name credential.</summary>
	UserName,
	/// <summary>Specifies a password credential.</summary>
	Password,
	/// <summary>Specifies a PIN credential.</summary>
	Pin,
	/// <summary>Specifies a key credential.</summary>
	Key,
	/// <summary>Specifies a generic credential.</summary>
	Generic,
	/// <summary>Specifies the Windows user name credential.</summary>
	WindowsUserName,
	/// <summary>Specifies the Windows password credential.</summary>
	WindowsPassword,
	Certificate,
	CertificatePassword
}

using System.Security;

namespace Microsoft.BusinessData.SystemSpecific;

/// <summary>Represents an interface for customizing implementations of SOAP header authentications for the Windows Communication Foundation (WCF) connector.</summary>
public interface IUsernamePassword
{
	/// <summary>Gets or sets a user name credential secure string.</summary>
	/// <returns>The user name credential secure string.</returns>
	SecureString UserName { get; set; }

	/// <summary>Gets or sets a password credential secure string.</summary>
	/// <returns>The password credential secure string.</returns>
	SecureString Password { get; set; }
}

using System;
using System.Security;

namespace Microsoft.BusinessData.Infrastructure.SecureStore;

/// <summary>Defines two properties to retrieve the credential type and information.</summary>
public interface ISecureStoreCredential : IDisposable
{
	/// <summary>Retrieves the credential information.</summary>
	/// <returns>A secure string that contains the credential information.</returns>
	SecureString Credential { get; }

	/// <summary>Retrieves the credential type.</summary>
	/// <returns>A type that indicates the credential type.</returns>
	SecureStoreCredentialType CredentialType { get; }
}

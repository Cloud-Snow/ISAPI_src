namespace Microsoft.BusinessData.Infrastructure.SecureStore;

/// <summary>Represents a single sign-on (SSO) provider that can be implemented to replace the default SSO provider.
/// </summary>
public interface ISecureStoreProvider
{
	/// <summary>Provides information about the single sign-on (SSO) provider.</summary>
	/// <returns>The information about the SSO provider.</returns>
	ISecureStoreProviderInformation ProviderInformation { get; }

	/// <summary>Returns the secure store credentials for the specified application identifier. </summary>
	/// <returns>The collection of credentials.</returns>
	/// <param name="appId">The target application identifier.</param>
	SecureStoreCredentialCollection GetCredentials(string appId);

	/// <summary>Returns the secure store credentials for the specified target application identifier. </summary>
	/// <returns>Type: <see cref="T:Microsoft.BusinessData.Infrastructure.SecureStore.SecureStoreCredentialCollection" />The collection of credentials.</returns>
	/// <param name="appId">The target application identifier.</param>
	SecureStoreCredentialCollection GetRestrictedCredentials(string appId);

	/// <summary>Returns a ticket that can be used later to retrieve credentials.</summary>
	/// <returns>A ticket string (base64 encoded).</returns>
	string IssueTicket();

	/// <summary>Returns the credentials for the specified ticket and the specified application identifier.</summary>
	/// <returns>The collection of credentials.</returns>
	/// <param name="ticket">The ticket to redeem.</param>
	/// <param name="appId">The target application identifier.</param>
	SecureStoreCredentialCollection GetCredentialsUsingTicket(string ticket, string appId);

	void DeleteCredentials(string appId);
}

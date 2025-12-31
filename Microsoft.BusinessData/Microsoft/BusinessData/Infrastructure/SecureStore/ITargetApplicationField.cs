namespace Microsoft.BusinessData.Infrastructure.SecureStore;

/// <summary>Defines properties that retrieve information on the target application field.</summary>
public interface ITargetApplicationField
{
	/// <summary>Retrieves the name of the field, such as User Name or Password.</summary>
	/// <returns>The name of the field.</returns>
	string Name { get; }

	/// <summary>Retrieves a value indicating whether the field should be masked in the user interface.</summary>
	/// <returns>true to mask the field; otherwise, false.</returns>
	bool IsMasked { get; }

	/// <summary>Retrieves the credential type for this field.</summary>
	/// <returns>The field credential type.</returns>
	SecureStoreCredentialType CredentialType { get; }
}

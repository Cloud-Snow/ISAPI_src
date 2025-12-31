using Microsoft.BusinessData.Infrastructure.SecureStore;

namespace Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;

internal class CredentialField
{
	internal string fieldName;

	internal bool isMasked;

	internal SecureStoreCredentialType credentialType;

	internal CredentialField(string name, bool masked, SecureStoreCredentialType fieldType)
	{
		fieldName = name;
		isMasked = masked;
		credentialType = fieldType;
	}
}

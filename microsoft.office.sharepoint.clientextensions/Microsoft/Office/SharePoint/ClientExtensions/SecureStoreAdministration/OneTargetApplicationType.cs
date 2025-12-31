using Microsoft.BusinessData.Infrastructure.SecureStore;

namespace Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;

internal class OneTargetApplicationType
{
	internal string displayName;

	internal TargetApplicationType appType;

	internal OneTargetApplicationType(string name, TargetApplicationType type)
	{
		displayName = name;
		appType = type;
	}
}

using Microsoft.Ceres.Flighting;

namespace Microsoft.Office.Server.Search.Analytics.SignalStore;

internal class SignalStoreBlockMisbehavingUsersFlighted : Microsoft.Office.Server.Search.Analytics.SignalStore.IFlighted
{
	public bool IsFlighted()
	{
		return VariantConfiguration.IsFeatureEnabled(ExpFeatureId.SignalStoreBlockMisbehavingUsers);
	}
}

using Microsoft.Ceres.Flighting;

namespace Microsoft.Office.Server.Search.Analytics.SignalStore;

internal class VariantConfigurationWrapper : Microsoft.Office.Server.Search.Analytics.SignalStore.IVariantConfiguration
{
	public bool IsFeatureEnabled(string featureId)
	{
		return VariantConfiguration.IsFeatureEnabled(featureId);
	}
}

using System.ComponentModel;

namespace Microsoft.SharePoint.WorkManagement.Client;

[EditorBrowsable(EditorBrowsableState.Never)]
public static class ProviderRefreshStatusPropertyNames
{
	public const string ProviderKey = "ProviderKey";

	public const string ProviderLocalizedName = "ProviderLocalizedName";

	public const string RefreshFinished = "RefreshFinished";

	public const string RefreshStarted = "RefreshStarted";

	public const string RootLocationId = "RootLocationId";
}

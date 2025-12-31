using Microsoft.SharePoint.Client.Idcrl;

namespace Microsoft.SharePoint.Client;

internal static class SharePointOnlineAuthenticationProviderHelper
{
	internal static ISharePointOnlineAuthenticationProvider CreateDefaultProvider()
	{
		return new SharePointOnlineAuthenticationProvider();
	}
}

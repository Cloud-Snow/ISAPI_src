using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Social;

internal static class YammerSwitch
{
	internal static bool IsEnabled
	{
		get
		{
			bool result = false;
			SPServiceContext current = SPServiceContext.Current;
			if (current != null)
			{
				Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(current);
				if (proxy != null)
				{
					result = proxy.YammerEnabled;
				}
			}
			return result;
		}
	}
}

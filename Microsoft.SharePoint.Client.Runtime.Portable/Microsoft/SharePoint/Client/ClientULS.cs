namespace Microsoft.SharePoint.Client;

internal static class ClientULS
{
	internal static void SendTraceTag(uint tagId, ClientTraceCategory category, ClientTraceLevel traceLevel, string format, params object[] args)
	{
		PlatformService.CheckPlatformServiceLibrary();
		PlatformService.Instance.SendTraceTag(tagId, category, traceLevel, format, args);
	}
}

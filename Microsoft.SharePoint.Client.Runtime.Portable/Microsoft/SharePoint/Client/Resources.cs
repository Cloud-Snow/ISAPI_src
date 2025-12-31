using System.Reflection;
using System.Resources;

namespace Microsoft.SharePoint.Client;

public static class Resources
{
	private const string ResourceFileId = "Microsoft.SharePoint.Client.Runtime.Portable";

	private static ResourceManager s_resourceManager = new ResourceManager("Microsoft.SharePoint.Client.Runtime.Portable", typeof(Resources).GetTypeInfo().Assembly);

	public static string GetString(string resourceId)
	{
		return s_resourceManager.GetString(resourceId);
	}

	public static string GetString(string resourceId, params object[] args)
	{
		string format = s_resourceManager.GetString(resourceId);
		return string.Format(format, args);
	}
}

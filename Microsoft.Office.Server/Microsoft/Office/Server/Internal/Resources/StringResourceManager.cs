using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Internal.Resources;

internal class StringResourceManager
{
	private static SPResourceManager resourceManager;

	private static CultureInfo defaultCulture;

	private StringResourceManager()
	{
	}

	[FileIOPermission(SecurityAction.Assert, AllFiles = (FileIOPermissionAccess.Read | FileIOPermissionAccess.PathDiscovery))]
	static StringResourceManager()
	{
		AssemblyName name = Assembly.GetExecutingAssembly().GetName();
		AssemblyName assemblyName = new AssemblyName();
		assemblyName.Name = "Microsoft.Office.Server.intl";
		assemblyName.Version = name.Version;
		assemblyName.SetPublicKey(name.GetPublicKey());
		assemblyName.CultureInfo = CultureInfo.InvariantCulture;
		Assembly assembly = Assembly.Load(assemblyName);
		resourceManager = new SPResourceManager("Microsoft.Office.Server.Strings", assembly);
		defaultCulture = SPGlobalAdmin.ServerCulture;
	}

	internal static string GetString(LocStringId resourceId)
	{
		return GetString(resourceId.ToString());
	}

	internal static string GetVersionedString15(LocStringId resourceId)
	{
		string text = resourceId.ToString();
		if (SPUtility.ContextCompatibilityLevel >= 15)
		{
			text += "_15";
		}
		return GetString(text);
	}

	internal static string GetString(string resourceName)
	{
		if (HttpContext.Current != null)
		{
			return resourceManager.GetString(resourceName, Thread.CurrentThread.CurrentUICulture);
		}
		return GetStringUsingInstalledLanguage(resourceName);
	}

	internal static string GetStringWithCultureInfo(string resourceName, CultureInfo cultureInfo)
	{
		return resourceManager.GetString(resourceName, cultureInfo);
	}

	internal static string GetStringUsingInstalledLanguage(string resourceName)
	{
		return resourceManager.GetString(resourceName, defaultCulture);
	}
}

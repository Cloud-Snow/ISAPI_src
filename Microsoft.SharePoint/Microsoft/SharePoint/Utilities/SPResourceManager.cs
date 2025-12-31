using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Resources;
using System.Security.Permissions;
using System.Threading;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Utilities;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class SPResourceManager : ResourceManager
{
	private const string DlsKeyName = "SOFTWARE\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Dls";

	private static volatile bool dlsLoaded = false;

	private static MethodInfo dlsCreateResourceManager = null;

	private ResourceManager innerResourceManager;

	private MethodInfo innerOverrideStringMethod;

	private static readonly string DlsResourceManagerFactoryTypeValueName = "ResourceManagerFactoryType";

	internal static bool LoadDls()
	{
		if (!dlsLoaded)
		{
			Interlocked.CompareExchange(ref dlsCreateResourceManager, FindDls(), null);
			dlsLoaded = true;
		}
		return dlsCreateResourceManager != null;
	}

	public SPResourceManager(string baseName, Assembly assembly)
		: base(baseName, assembly)
	{
		if (!LoadDls())
		{
			return;
		}
		try
		{
			innerResourceManager = (ResourceManager)dlsCreateResourceManager.Invoke(null, new object[2] { baseName, assembly });
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6132928u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Failed to create an instance of the overriding Dls SPResourceManager class. Exception: {0}", ex);
			if (!(ex is TargetException) && !(ex is ArgumentException) && !(ex is TargetInvocationException) && !(ex is TargetParameterCountException) && !(ex is MethodAccessException) && !(ex is InvalidOperationException))
			{
				throw;
			}
			innerResourceManager = null;
		}
	}

	public override string GetString(string name, CultureInfo culture)
	{
		if (innerResourceManager != null)
		{
			return innerResourceManager.GetString(name, culture);
		}
		return base.GetString(name, culture);
	}

	public override object GetObject(string name, CultureInfo culture)
	{
		if (innerResourceManager != null)
		{
			return innerResourceManager.GetObject(name, culture);
		}
		return base.GetObject(name, culture);
	}

	private static MethodInfo FindDls()
	{
		using RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Dls", writable: false);
		if (registryKey != null)
		{
			string text = registryKey.GetValue(DlsResourceManagerFactoryTypeValueName) as string;
			if (!string.IsNullOrWhiteSpace(text))
			{
				try
				{
					return Type.GetType(text, throwOnError: true, ignoreCase: false).GetMethod("CreateResourceManager");
				}
				catch (FileLoadException)
				{
				}
				catch (BadImageFormatException)
				{
				}
				catch (AmbiguousMatchException)
				{
				}
				catch (TypeInitializationException)
				{
				}
			}
		}
		return null;
	}

	internal bool OverrideString(string name, CultureInfo culture, ref string value)
	{
		if (innerResourceManager == null)
		{
			return false;
		}
		Interlocked.CompareExchange(ref innerOverrideStringMethod, innerResourceManager.GetType().GetMethod("OverrideString"), null);
		if (innerOverrideStringMethod == null)
		{
			return false;
		}
		object[] array = new object[3] { name, culture, value };
		if (!(bool)innerOverrideStringMethod.Invoke(innerResourceManager, array))
		{
			return false;
		}
		value = array[2] as string;
		return true;
	}
}

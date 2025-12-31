using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Win32;

namespace Microsoft.Search.Administration.Security;

internal class ComponentsRegistry : Microsoft.Search.Administration.Security.RegistryRoot
{
	internal IEnumerable<Microsoft.Search.Administration.Security.ComponentRegistry> ComponentRegistries
	{
		get
		{
			using RegistryKey registryKey = GetRegistryKey(Registry.LocalMachine, KeyPath);
			string[] subKeyNames = registryKey.GetSubKeyNames();
			List<Microsoft.Search.Administration.Security.ComponentRegistry> list = new List<Microsoft.Search.Administration.Security.ComponentRegistry>();
			string[] array = subKeyNames;
			foreach (string componentName in array)
			{
				list.Add(new Microsoft.Search.Administration.Security.ComponentRegistry(componentName));
			}
			return list;
		}
	}

	protected virtual string KeyName => "Components";

	protected virtual string KeyPath => base.SearchRegistryRoot + "\\" + KeyName;

	internal ComponentsRegistry()
		: base("Software\\Microsoft\\Office Server\\16.0\\Search")
	{
	}

	internal void EnsureExists()
	{
		EnsureKeyExists(KeyPath);
	}

	internal void EnsureDoesNotExist()
	{
		EnsureKeyDoesNotExist(KeyPath);
	}

	internal Microsoft.Search.Administration.Security.ComponentRegistry GetChild(string componentName)
	{
		return new Microsoft.Search.Administration.Security.ComponentRegistry(componentName);
	}

	protected void EnsureKeyExists(string path)
	{
		using (GetRegistryKey(Registry.LocalMachine, path))
		{
		}
	}

	protected void EnsureKeyDoesNotExist(string path)
	{
		int num = path.LastIndexOf('\\');
		string name = path.Substring(0, num);
		using RegistryKey registryKey = Registry.LocalMachine.OpenSubKey(name, RegistryKeyPermissionCheck.ReadWriteSubTree);
		if (registryKey == null)
		{
			return;
		}
		ULS.SendTraceTag(1684878699u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Removing registry key {0}", path);
		try
		{
			if (registryKey.OpenSubKey(path.Substring(num + 1)) != null)
			{
				registryKey.DeleteSubKeyTree(path.Substring(num + 1));
			}
		}
		catch (ArgumentException)
		{
		}
	}
}

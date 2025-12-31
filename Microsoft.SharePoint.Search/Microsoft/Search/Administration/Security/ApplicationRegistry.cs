using System;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.Win32;

namespace Microsoft.Search.Administration.Security;

internal class ApplicationRegistry : ApplicationsRegistry
{
	private string m_Application;

	private string Application => m_Application;

	protected string ApplicationKeyPath => base.ApplicationsKeyPath + "\\" + Application;

	internal ApplicationRegistry(string stringSearchRegistryRoot, string stringApplication)
		: base(stringSearchRegistryRoot)
	{
		m_Application = stringApplication;
	}

	internal ApplicationRegistry(string stringApplication)
		: this("Software\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Search", stringApplication)
	{
	}

	internal override bool Provision()
	{
		using (GetRegistryKey(Microsoft.Win32.Registry.LocalMachine, ApplicationKeyPath))
		{
		}
		return true;
	}

	internal override void Unprovision()
	{
		using (RegistryKey registryKey = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(ApplicationKeyPath, RegistryKeyPermissionCheck.ReadSubTree))
		{
			if (registryKey == null)
			{
				return;
			}
		}
		using RegistryKey registryKey2 = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(base.ApplicationsKeyPath, RegistryKeyPermissionCheck.ReadWriteSubTree);
		if (registryKey2 == null)
		{
			return;
		}
		ULS.SendTraceTag(1684878691u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Remove the application registry sub tree '{0}'.", Application);
		try
		{
			registryKey2.DeleteSubKeyTree(Application);
		}
		catch (ArgumentException)
		{
		}
	}

	internal void DeleteAllExceptConnectionStrings()
	{
		ULS.SendTraceTag(1731294329u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "removing all registry information except for the connection strings for gatherer application {0}", Application);
		using (RegistryKey registryKey = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(ApplicationKeyPath, RegistryKeyPermissionCheck.ReadWriteSubTree))
		{
			if (registryKey != null)
			{
				string[] subKeyNames = registryKey.GetSubKeyNames();
				foreach (string text in subKeyNames)
				{
					if (!string.Equals(text, "ResourceManager", StringComparison.OrdinalIgnoreCase))
					{
						try
						{
							registryKey.DeleteSubKeyTree(text);
						}
						catch (ArgumentException)
						{
						}
					}
				}
				string[] valueNames = registryKey.GetValueNames();
				foreach (string name in valueNames)
				{
					try
					{
						registryKey.DeleteValue(name);
					}
					catch (ArgumentException)
					{
					}
				}
			}
		}
		using RegistryKey registryKey2 = Microsoft.Win32.Registry.LocalMachine.OpenSubKey("Software\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Search\\Setup\\ContentIndexCommon\\LanguageResources\\Override", RegistryKeyPermissionCheck.ReadWriteSubTree);
		try
		{
			registryKey2?.DeleteSubKeyTree(Application);
		}
		catch (ArgumentException)
		{
		}
	}

	internal void DisableGathererApplicationLoad()
	{
		using RegistryKey registryKey = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(ApplicationKeyPath, RegistryKeyPermissionCheck.ReadWriteSubTree);
		if (registryKey != null)
		{
			ULS.SendTraceTag(1684878692u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Disabling the gatherer application '{0}' by setting the default value to \"\".", Application);
			registryKey.SetValue(null, string.Empty);
		}
	}

	internal static void InstallConnectionStrings(SPSearchServiceInstance application, string gathererApplicationName)
	{
		InstallConnectionStrings("Software\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Search", application, gathererApplicationName);
	}

	internal static void InstallConnectionStrings(string registryKey, SPSearchServiceInstance application, string gathererApplicationName)
	{
		if (!(application == null) && !(application.SearchAdminDatabase == null))
		{
			string[] array = null;
			string[] array2 = null;
			string[] searchCrawlStoreIds = null;
			string[] searchLinksStoreLegacyConnectionStrings = null;
			string[] searchLinksStoreConnectionStrings = null;
			string[] searchLinksStoreIds = null;
			string[] searchAnalyticsReportingStoreLegacyConnectionStrings = null;
			string[] searchAnalyticsReportingStoreConnectionStrings = null;
			string[] searchAnalyticsReportingStoreIds = null;
			new DataAccessRegistry(registryKey, gathererApplicationName, new string[1] { application.SearchDatabase.LegacyDatabaseConnectionString }, new string[1] { application.SearchDatabase.DatabaseConnectionString }, searchCrawlStoreIds, searchLinksStoreLegacyConnectionStrings, searchLinksStoreConnectionStrings, searchLinksStoreIds, searchAnalyticsReportingStoreLegacyConnectionStrings, searchAnalyticsReportingStoreConnectionStrings, searchAnalyticsReportingStoreIds, application.SearchAdminDatabase.LegacyDatabaseConnectionString, application.SearchAdminDatabase.DatabaseConnectionString).Provision();
		}
	}
}

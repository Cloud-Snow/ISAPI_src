using System;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.Win32;

namespace Microsoft.Search.Administration.Security;

internal class DataAccessRegistry : ApplicationRegistry
{
	private string[] SearchCrawlStoreLegacyConnectionStrings;

	private string[] SearchCrawlStoreConnectionStrings;

	private string[] SearchLinksStoreLegacyConnectionStrings;

	private string[] SearchLinksStoreConnectionStrings;

	private string[] SearchAnalyticsReportingStoreLegacyConnectionStrings;

	private string[] SearchAnalyticsReportingStoreConnectionStrings;

	private string SearchDatabaseLegacyConnectionString = string.Empty;

	private string SearchDatabaseConnectionString = string.Empty;

	private string SearchAdminDatabaseConnectionString = string.Empty;

	private string SearchAdminDatabaseLegacyConnectionString = string.Empty;

	protected string DataAccessKeyPath => base.ApplicationKeyPath + "\\ResourceManager";

	internal DataAccessRegistry(string searchRegistryRoot, string application, string[] searchCrawlStoreLegacyConnectionStrings, string[] searchCrawlStoreConnectionStrings, string[] searchCrawlStoreIds, string[] searchLinksStoreLegacyConnectionStrings, string[] searchLinksStoreConnectionStrings, string[] searchLinksStoreIds, string[] searchAnalyticsReportingStoreLegacyConnectionStrings, string[] searchAnalyticsReportingStoreConnectionStrings, string[] searchAnalyticsReportingStoreIds, string searchAdminDatabaseLegacyConnectionString, string searchAdminDatabaseConnectionString)
		: base(searchRegistryRoot, application)
	{
		if (searchCrawlStoreLegacyConnectionStrings != null && searchCrawlStoreConnectionStrings != null)
		{
			SearchCrawlStoreLegacyConnectionStrings = searchCrawlStoreLegacyConnectionStrings;
			SearchCrawlStoreConnectionStrings = searchCrawlStoreConnectionStrings;
		}
		if (searchLinksStoreLegacyConnectionStrings != null && searchLinksStoreConnectionStrings != null)
		{
			SearchLinksStoreLegacyConnectionStrings = searchLinksStoreLegacyConnectionStrings;
			SearchLinksStoreConnectionStrings = searchLinksStoreConnectionStrings;
		}
		if (searchAdminDatabaseLegacyConnectionString != null && searchAdminDatabaseConnectionString != null)
		{
			SearchAdminDatabaseLegacyConnectionString = searchAdminDatabaseLegacyConnectionString.Trim();
			SearchAdminDatabaseConnectionString = searchAdminDatabaseConnectionString.Trim();
			SearchDatabaseLegacyConnectionString = SearchAdminDatabaseLegacyConnectionString;
			SearchDatabaseConnectionString = SearchAdminDatabaseConnectionString;
		}
	}

	internal DataAccessRegistry(string searchRegistryRoot, string application)
		: base(searchRegistryRoot, application)
	{
	}

	internal override bool Provision()
	{
		base.Provision();
		using (RegistryKey key = GetRegistryKey(Microsoft.Win32.Registry.LocalMachine, DataAccessKeyPath))
		{
			Registry.EnsureValue(key, "LegacySearch", SearchDatabaseLegacyConnectionString);
			Registry.EnsureValue(key, "LegacyAdmin", SearchAdminDatabaseLegacyConnectionString);
			Registry.EnsureValue(key, "Search", SearchDatabaseConnectionString);
			Registry.EnsureValue(key, "Admin", SearchAdminDatabaseConnectionString);
			if (SearchCrawlStoreLegacyConnectionStrings != null && SearchCrawlStoreConnectionStrings != null && SearchCrawlStoreLegacyConnectionStrings.Length > 0 && SearchCrawlStoreConnectionStrings.Length > 0)
			{
				Registry.EnsureValue(key, "LegacyGatherer", SearchCrawlStoreLegacyConnectionStrings[0]);
				Registry.EnsureValue(key, "Gatherer", SearchCrawlStoreConnectionStrings[0]);
			}
			if (SearchLinksStoreLegacyConnectionStrings != null && SearchLinksStoreConnectionStrings != null && SearchLinksStoreLegacyConnectionStrings.Length > 0 && SearchLinksStoreConnectionStrings.Length > 0)
			{
				Registry.EnsureValue(key, "LegacyLinks", SearchLinksStoreLegacyConnectionStrings[0]);
				Registry.EnsureValue(key, "Links", SearchLinksStoreConnectionStrings[0]);
			}
			if (SearchAnalyticsReportingStoreLegacyConnectionStrings != null && SearchAnalyticsReportingStoreConnectionStrings != null && SearchAnalyticsReportingStoreLegacyConnectionStrings.Length > 0 && SearchAnalyticsReportingStoreConnectionStrings.Length > 0)
			{
				Registry.EnsureValue(key, "LegacyAnalyticsReporting", SearchAnalyticsReportingStoreLegacyConnectionStrings[0]);
				Registry.EnsureValue(key, "AnalyticsReporting", SearchAnalyticsReportingStoreConnectionStrings[0]);
			}
		}
		return true;
	}

	internal override void Unprovision()
	{
		try
		{
			ULS.SendTraceTag(1684878708u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Remove application SQL connection strings from '{0}'.", DataAccessKeyPath);
			Microsoft.Win32.Registry.LocalMachine.DeleteSubKeyTree(DataAccessKeyPath);
		}
		catch (ArgumentException)
		{
		}
	}
}

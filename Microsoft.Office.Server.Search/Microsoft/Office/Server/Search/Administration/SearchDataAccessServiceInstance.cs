using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Search.Administration.Security;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("94812773-2823-42B5-86F1-050A0F2050BC")]
internal sealed class SearchDataAccessServiceInstance : SPServiceInstance, ISharedServiceInstance
{
	private const string SearchRegistryRoot = "Software\\Microsoft\\Office Server\\16.0\\Search";

	private const double AvailableFreeSpaceTopMargin = 1.1;

	private const double AvailableFreeSpaceBottomMargin = 0.9;

	[Persisted]
	private string ipAddress;

	[Persisted]
	private string defaultInstallationIndexLocation;

	[Persisted]
	private string systemDrive;

	[Persisted]
	private Dictionary<string, long> availableFreeSpacePerDrive;

	internal string IPAddress => ipAddress;

	internal string DefaultInstallationIndexLocation => defaultInstallationIndexLocation;

	internal string SystemDrive => systemDrive;

	internal Dictionary<string, long> AvailableFreeSpacePerDrive
	{
		get
		{
			if (availableFreeSpacePerDrive == null)
			{
				availableFreeSpacePerDrive = new Dictionary<string, long>();
			}
			return availableFreeSpacePerDrive;
		}
	}

	public override bool Hidden => true;

	public bool RequiresAdministrationService => false;

	public override string DisplayName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchDataAccessServiceInstance_FriendlyName_Text);

	public SearchDataAccessServiceInstance()
	{
	}

	public SearchDataAccessServiceInstance(SPServer server, SPService service)
		: this(string.Empty, server, service)
	{
	}

	public SearchDataAccessServiceInstance(string name, SPServer server, SPService service)
		: base(name, server, service)
	{
		if (typeof(SearchService) != service.GetType())
		{
			throw new ArgumentException("service");
		}
		base.Status = SPObjectStatus.Online;
	}

	public override void Provision()
	{
		bool persistedPropertyChanged = false;
		if (SPServer.Local == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoFarm));
		}
		if (SPServer.Local != base.Server)
		{
			throw new InvalidOperationException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncorrectServer), base.Server.Name));
		}
		if (base.Status != SPObjectStatus.Provisioning)
		{
			ULS.SendTraceTag(1684747061u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchDataAccessServiceInstance: Updating Status to Provisioning...");
			base.Status = SPObjectStatus.Provisioning;
			persistedPropertyChanged = true;
			ULS.SendTraceTag(1684747062u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Update done.");
		}
		CheckForPropertyUpdates(ref persistedPropertyChanged);
		if (persistedPropertyChanged)
		{
			try
			{
				Update();
			}
			catch (SPUpdatedConcurrencyException)
			{
				UpdateWithRetrying();
			}
		}
		base.Provision();
	}

	private void UpdateWithRetrying()
	{
		int num = 3;
		Exception ex = null;
		bool persistedPropertyChanged = false;
		while (num > 0)
		{
			num--;
			Microsoft.Office.Server.Search.Administration.SearchDataAccessServiceInstance searchDataAccessServiceInstance = Clone() as Microsoft.Office.Server.Search.Administration.SearchDataAccessServiceInstance;
			if (searchDataAccessServiceInstance != null)
			{
				if (searchDataAccessServiceInstance.Status != base.Status)
				{
					searchDataAccessServiceInstance.Status = base.Status;
					persistedPropertyChanged = true;
				}
				searchDataAccessServiceInstance.CheckForPropertyUpdates(ref persistedPropertyChanged);
				if (!persistedPropertyChanged)
				{
					return;
				}
				try
				{
					searchDataAccessServiceInstance.Update();
					ULS.SendTraceTag(1881945u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Updated SearchDataAccessServiceInstance with new persisted values.");
					return;
				}
				catch (SPUpdatedConcurrencyException ex2)
				{
					ex = ex2;
					ULS.SendTraceTag(1881946u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Updating SearchDataAccessServiceInstance failed and retrying.");
				}
			}
			else
			{
				ULS.SendTraceTag(1881947u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Updating SearchDataAccessServiceInstance failed and retrying.");
				ex = new InvalidOperationException("Cloning of SearchDataAccessServiceInstance returned null value.");
			}
		}
		ULS.SendTraceTag(1881948u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Updating SearchDataAccessServiceInstance failed.");
		if (ex != null)
		{
			throw ex;
		}
	}

	public void Synchronize()
	{
		Synchronize(calledFromSearchServiceInstance: false);
	}

	internal void Synchronize(bool calledFromSearchServiceInstance)
	{
		bool persistedPropertyChanged = false;
		ULS.SendTraceTag(1684747063u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "synchronizing search data access service instance if needed");
		if (SPServer.Local == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoFarm));
		}
		if (SPServer.Local.Id != base.Server.Id)
		{
			throw new InvalidOperationException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncorrectServer), base.Server.Name));
		}
		if (!calledFromSearchServiceInstance)
		{
			SearchServiceInstance value = base.Server.ServiceInstances.GetValue<SearchServiceInstance>();
			if (value != null && value.Status == SPObjectStatus.Online)
			{
				ULS.SendTraceTag(1684747064u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "not synchronizing search data access service instance from this job because the search service instance is Online");
				return;
			}
		}
		ULS.SendTraceTag(1701209648u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "synchronizing search data access service instance");
		Microsoft.Office.Server.Search.Administration.PrepareQuerySuggestionsJobDefinition.EnsureInstantiated(base.Service as SearchService);
		Microsoft.Office.Server.Search.Administration.QueryLogJobDefinition.EnsureInstantiated(base.Service as SearchService);
		CheckForPropertyUpdates(ref persistedPropertyChanged);
		if (persistedPropertyChanged)
		{
			try
			{
				Update();
			}
			catch (SPUpdatedConcurrencyException)
			{
				UpdateWithRetrying();
			}
		}
		IDictionary legitimateGathererApplicationNames = new HybridDictionary(caseInsensitive: true);
		SynchronizeSearchServiceApplications(legitimateGathererApplicationNames, out var unprovisionApps);
		if (unprovisionApps)
		{
			new Microsoft.Search.Administration.Security.ApplicationsRegistry("Software\\Microsoft\\Office Server\\16.0\\Search").UnprovisionStaleApplications(legitimateGathererApplicationNames);
		}
		ULS.SendTraceTag(1684747106u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchDataAccessServiceInstance.Synchronize(): End.");
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		if (SPServerRole.SingleServerFarm != serverRole && SPServerRole.Search != serverRole)
		{
			return SPServerRole.WebFrontEnd == serverRole;
		}
		return true;
	}

	private void SynchronizeSearchServiceApplications(IDictionary legitimateGathererApplicationNames, out bool unprovisionApps)
	{
		unprovisionApps = true;
		foreach (SearchServiceApplication searchApplication in ((SearchService)base.Service).SearchApplications)
		{
			if (searchApplication == null)
			{
				continue;
			}
			if (searchApplication.ActiveRestoreIsRunning)
			{
				unprovisionApps = false;
				continue;
			}
			bool flag = true;
			if (searchApplication.Status == SPObjectStatus.Upgrading || searchApplication.Status == SPObjectStatus.Provisioning || searchApplication.Status == SPObjectStatus.Offline || searchApplication.Status == SPObjectStatus.Online)
			{
				ULS.SendTraceTag(1684747065u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchDataAccessServiceInstance.Synchronize(): SearchApplication '{0}' is '{1}'; Keep search gatherer application.", searchApplication.Name, searchApplication.Status.ToString());
			}
			else
			{
				flag = false;
				ULS.SendTraceTag(1684747105u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchDataAccessServiceInstance.Synchronize(): Search application '{0}' is '{1}'; Remove the search gatherer application.", searchApplication.Name, searchApplication.Status.ToString());
			}
			List<string> list = new List<string>();
			try
			{
				string applicationName = searchApplication.ApplicationName;
				legitimateGathererApplicationNames.Add(applicationName, flag);
				list.Add(applicationName);
				foreach (CrawlComponent item in (IEnumerable<CrawlComponent>)searchApplication.CrawlComponents)
				{
					if (item.Server == SearchServiceInstance.GetInstance(base.Server.Name))
					{
						legitimateGathererApplicationNames.Add(item.Name, flag);
						list.Add(item.Name);
					}
				}
				if (!flag || searchApplication.Status == SPObjectStatus.Offline)
				{
					continue;
				}
				foreach (string item2 in list)
				{
					Microsoft.Search.Administration.Security.ApplicationRegistry.InstallConnectionStrings(searchApplication, item2);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1714910320u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "SearchDataAccessServiceInstance.SynchronizeSearchServiceApplications(): Exception has been caught when synchronizing Search Application '{0}', exception: '{1}'", searchApplication.ApplicationName, ex.ToString());
				unprovisionApps = false;
			}
		}
	}

	private void CheckForPropertyUpdates(ref bool persistedPropertyChanged)
	{
		string iPAddress = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IPAddress;
		if (!string.IsNullOrEmpty(iPAddress) && (string.IsNullOrEmpty(ipAddress) || !ipAddress.Equals(iPAddress, StringComparison.OrdinalIgnoreCase)))
		{
			ipAddress = iPAddress;
			persistedPropertyChanged = true;
		}
		if (SPServer.LocalServerRole != SPServerRole.WebFrontEnd)
		{
			string value = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.DefaultInstallationIndexLocation;
			if (!string.IsNullOrEmpty(value) && (string.IsNullOrEmpty(defaultInstallationIndexLocation) || !defaultInstallationIndexLocation.Equals(value, StringComparison.OrdinalIgnoreCase)))
			{
				defaultInstallationIndexLocation = value;
				persistedPropertyChanged = true;
			}
		}
		string value2 = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SystemDrive;
		if (!string.IsNullOrEmpty(value2) && (string.IsNullOrEmpty(systemDrive) || !systemDrive.Equals(value2, StringComparison.OrdinalIgnoreCase)))
		{
			systemDrive = value2;
			persistedPropertyChanged = true;
		}
		DriveInfo[] drives = DriveInfo.GetDrives();
		if (drives == null)
		{
			return;
		}
		bool flag = AvailableFreeSpacePerDrive.Count == 0;
		DriveInfo[] array = drives;
		foreach (DriveInfo driveInfo in array)
		{
			bool flag2 = false;
			long num = 0L;
			string key = string.Empty;
			if (!flag)
			{
				foreach (string key2 in AvailableFreeSpacePerDrive.Keys)
				{
					if (string.Equals(key2, driveInfo.Name, StringComparison.OrdinalIgnoreCase))
					{
						key = key2;
						num = AvailableFreeSpacePerDrive[key2];
						flag2 = true;
						break;
					}
				}
			}
			if (!driveInfo.IsReady || driveInfo.DriveType != DriveType.Fixed || !driveInfo.DriveFormat.Equals("NTFS", StringComparison.OrdinalIgnoreCase) || !driveInfo.RootDirectory.Exists)
			{
				if (flag2)
				{
					AvailableFreeSpacePerDrive.Remove(key);
					persistedPropertyChanged = true;
				}
			}
			else if (flag2)
			{
				if ((double)driveInfo.AvailableFreeSpace > (double)num * 1.1 || (double)driveInfo.AvailableFreeSpace < (double)num * 0.9)
				{
					AvailableFreeSpacePerDrive[key] = driveInfo.AvailableFreeSpace;
					persistedPropertyChanged = true;
				}
			}
			else
			{
				AvailableFreeSpacePerDrive.Add(driveInfo.Name, driveInfo.AvailableFreeSpace);
				persistedPropertyChanged = true;
			}
		}
	}
}

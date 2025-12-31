using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Ceres.Common.Utils.Registry;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.Topology;
using Microsoft.Search.Administration.Security;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents an instance of the search index and query service.</summary>
[Guid("A138DA09-202B-4404-8019-713E316377FD")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SearchServiceInstance : SPWindowsServiceInstance, ISharedServiceInstance
{
	internal const uint COM_INVALID_PASSWORD = 2147943469u;

	[Obsolete]
	[Persisted]
	private Role m_Role;

	[Persisted]
	private string m_DefaultIndexLocation = string.Empty;

	[Persisted]
	internal long lastFarmAdminCredentialsVersion = -1L;

	[Persisted]
	private int minutesBetweenCrawlSchedulingAttempts = Microsoft.Office.Server.Search.Administration.IndexingScheduleJobDefinition.DefaultScheduleMinutes;

	private object compatibilityCheckLock;

	private object compatibilityCheckForComponent;

	/// <summary>Gets the role of the search service instance.</summary>
	[Obsolete("This value is no longer meaningful.")]
	public Role Role => m_Role;

	/// <summary>Specifies a dedicated Web server for indexing content.</summary>
	[Obsolete("This setting is no longer used. To enforce a dedicated Web front end for crawling, modify the hosts file wherever crawl components are created.")]
	public SPServer DedicatedWebFrontEndServer
	{
		get
		{
			return null;
		}
		set
		{
		}
	}

	/// <summary>Default index location for new search applications.</summary>
	public string DefaultIndexLocation
	{
		get
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684758838u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Getting SearchServiceInstance.DefaultIndexLocation '{0}'.", m_DefaultIndexLocation);
			if (string.IsNullOrEmpty(m_DefaultIndexLocation))
			{
				Microsoft.Office.Server.Search.Administration.SearchApi searchApi = Microsoft.Office.Server.Search.Administration.SearchApiFactory.CreateSearchApi(base.Server);
				string defaultInstallationIndexLocation = searchApi.DefaultInstallationIndexLocation;
				searchApi.ValidateApplicationPath(defaultInstallationIndexLocation, int.Parse("60000000"));
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7870431u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing SearchServiceInstance.DefaultIndexLocation from '{0}' to '{1}'.", m_DefaultIndexLocation, defaultInstallationIndexLocation);
				m_DefaultIndexLocation = defaultInstallationIndexLocation;
			}
			return m_DefaultIndexLocation;
		}
		set
		{
			string text = ((value == null) ? string.Empty : value.Trim());
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684758839u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing SearchServiceInstance.DefaultIndexLocation from '{0}' to '{1}'.", m_DefaultIndexLocation, text);
			Microsoft.Office.Server.Search.Administration.SearchApi searchApi = Microsoft.Office.Server.Search.Administration.SearchApiFactory.CreateSearchApi(base.Server);
			if (text.Length == 0)
			{
				text = searchApi.DefaultInstallationIndexLocation;
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684758840u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing SearchServiceInstance.DefaultIndexLocation to '{0}'.", text);
			}
			searchApi.ValidateApplicationPath(text, int.Parse("60000000"));
			m_DefaultIndexLocation = text;
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684758841u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceInstance.DefaultIndexLocation is set.");
		}
	}

	/// <summary>Specifies a read-only, case-insensitive collection of index locations for all provisioned search applications.</summary>
	[Obsolete("This information is available as the IndexLocation property of individual components.")]
	public NameValueCollection IndexLocations
	{
		get
		{
			NameValueCollection result = new NameValueCollection();
			foreach (SPServiceApplication searchApplication in SearchService.SearchApplications)
			{
				SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
				_ = searchServiceApplication == null;
			}
			return result;
		}
	}

	/// <summary>A brief summary or description of the service instance.</summary>
	/// <returns>
	/// Returns <see cref="T:System.String" />.
	/// </returns>
	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchService_Description_Text);

	/// <summary>Gets a link object that represents the action that manages the search service in SharePoint Central Administration.</summary>
	public override SPActionLink ManageLink => new SPActionLink("/searchfarmdashboard.aspx");

	/// <summary>Gets a link object that represents the action that starts the search service in SharePoint Central Administration.</summary>
	public override SPActionLink ProvisionLink => new SPActionLink(SPActionLinkType.UserInterface, "/_admin/serviceapplications.aspx", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.StartTopology_Confirmation_Text));

	/// <summary>Gets a link object that represents the action that stops the search service in SharePoint Central Administration.</summary>
	public override SPActionLink UnprovisionLink => new SPActionLink(SPActionLinkType.UserInterface, "/_admin/serviceapplications.aspx", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.StopTopology_Confirmation_Text));

	public int MinutesBetweenCrawlSchedulingAttempts
	{
		get
		{
			return minutesBetweenCrawlSchedulingAttempts;
		}
		set
		{
			minutesBetweenCrawlSchedulingAttempts = value;
		}
	}

	public ReadOnlyCollection<CrawlComponent> CrawlComponents
	{
		get
		{
			List<CrawlComponent> list = new List<CrawlComponent>();
			SearchService searchService = base.Service as SearchService;
			foreach (SPServiceApplication searchApplication in searchService.SearchApplications)
			{
				SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
				if (searchServiceApplication == null)
				{
					continue;
				}
				foreach (CrawlComponent item in (IEnumerable<CrawlComponent>)searchServiceApplication.CrawlComponents)
				{
					if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ServerNameEquals(item.ServerName, base.Server.Address))
					{
						list.Add(item);
					}
				}
			}
			return new ReadOnlyCollection<CrawlComponent>(list);
		}
	}

	public ReadOnlyCollection<AdminComponent> AdminComponents
	{
		get
		{
			List<AdminComponent> list = new List<AdminComponent>();
			SearchService searchService = base.Service as SearchService;
			foreach (SPServiceApplication searchApplication in searchService.SearchApplications)
			{
				SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
				if (!(searchServiceApplication == null) && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ServerNameEquals(searchServiceApplication.AdminComponent.ServerName, base.Server.Address))
				{
					list.Add(searchServiceApplication.AdminComponent);
				}
			}
			return new ReadOnlyCollection<AdminComponent>(list);
		}
	}

	public ReadOnlyCollection<SearchComponent> Components
	{
		get
		{
			List<SearchComponent> list = new List<SearchComponent>();
			foreach (CrawlComponent crawlComponent in CrawlComponents)
			{
				list.Add(crawlComponent);
			}
			foreach (AdminComponent adminComponent in AdminComponents)
			{
				list.Add(adminComponent);
			}
			return new ReadOnlyCollection<SearchComponent>(list);
		}
	}

	protected override bool ProvisionAutoStart => false;

	protected override bool ProvisionUpdateStatus => false;

	internal static SearchServiceInstance Local
	{
		get
		{
			if (null == SPServer.Local)
			{
				return null;
			}
			return SPServer.Local.ServiceInstances.GetValue<SearchServiceInstance>();
		}
	}

	internal object BackwardsCompatibilityCheckForComponent
	{
		get
		{
			lock (CompatibilityCheckLock)
			{
				object result = compatibilityCheckForComponent;
				if (compatibilityCheckForComponent != null)
				{
					compatibilityCheckForComponent = null;
				}
				return result;
			}
		}
	}

	private SearchService SearchService => (SearchService)base.Service;

	private object CompatibilityCheckLock
	{
		get
		{
			if (compatibilityCheckLock == null)
			{
				object value = new object();
				Interlocked.CompareExchange(ref compatibilityCheckLock, value, null);
			}
			return compatibilityCheckLock;
		}
	}

	/// <summary>Gets a value that indicates whether the service instance is part of a farm. </summary>
	/// <returns>
	/// Returns <see cref="T:System.Boolean" />. Returns false if the service is installed on a single server..
	/// </returns>
	public bool RequiresAdministrationService => SPServer.LocalServerRole != SPServerRole.SingleServer;

	static SearchServiceInstance()
	{
		RegistryUtils.ProductName = "Office Server\\16.0\\Search\\Ceres";
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SearchServiceInstance()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="server"></param>
	/// <param name="service"></param>
	public SearchServiceInstance(SPServer server, SPWindowsService service)
		: this(string.Empty, server, service)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="server"></param>
	/// <param name="service"></param>
	public SearchServiceInstance(string name, SPServer server, SPService service)
		: this(name, server, service as SPWindowsService)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="server"></param>
	/// <param name="service"></param>
	public SearchServiceInstance(string name, SPServer server, SPWindowsService service)
		: base(name, server, service)
	{
		if (typeof(SearchService) != service.GetType())
		{
			throw new ArgumentException("service");
		}
		Microsoft.Office.Server.Search.Administration.UnsafeNativeMethods.TraceLocalGroups();
	}

	internal bool IsAdmin(SearchServiceApplication application)
	{
		if (application.AdminComponent.Server != null)
		{
			return application.AdminComponent.Server == this;
		}
		return false;
	}

	/// <summary>Provisions a search service instance and configures the global settings for the search index and query service.</summary>
	public override void Provision()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759091u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceInstance: Entering Provision().");
		if (SPServer.Local == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoFarm));
		}
		SearchService service = base.Service as SearchService;
		if (string.IsNullOrEmpty(service.ContactEmail))
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.UpdateIgnoreSPUpdatedConcurrencyException("SearchServiceInstance.Provision: update the contact email of SearchService.", delegate
			{
				if (string.IsNullOrEmpty(service.ContactEmail))
				{
					service.ContactEmail = "someone@example.com";
					service.Update();
				}
			}, delegate
			{
				service = service.Clone() as SearchService;
			});
		}
		if (service.Status != SPObjectStatus.Online)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_ServiceIsOffline));
		}
		if (SPServer.LocalServerRole != SPServerRole.SingleServer && service.ProcessIdentity.CurrentIdentityType != IdentityType.SpecificUser)
		{
			bool flag = true;
			SPProcessAccount defaultServiceAccount = SPFarm.Local.DefaultServiceAccount;
			if (defaultServiceAccount != null)
			{
				string defaultServiceAccountUserName = defaultServiceAccount.LookupName();
				if (!string.IsNullOrEmpty(defaultServiceAccountUserName))
				{
					IdentityType identityType = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetIdentityType(defaultServiceAccountUserName);
					if (identityType == IdentityType.SpecificUser)
					{
						SPProcessIdentity searchServiceAccount = service.ProcessIdentity;
						if (searchServiceAccount == null)
						{
							throw new ArgumentNullException("service.ProcessIdentity");
						}
						Microsoft.Office.Server.Search.Administration.SearchAdminUtils.UpdateIgnoreSPUpdatedConcurrencyException("SearchServiceInstance.Provision: update the search service account to DefaultService Account.", delegate
						{
							if (searchServiceAccount.CurrentIdentityType != IdentityType.SpecificUser || !string.Equals(searchServiceAccount.Username, defaultServiceAccountUserName, StringComparison.InvariantCultureIgnoreCase))
							{
								searchServiceAccount.CurrentIdentityType = IdentityType.SpecificUser;
								searchServiceAccount.Username = defaultServiceAccountUserName;
								searchServiceAccount.Update();
							}
						}, delegate
						{
							searchServiceAccount = searchServiceAccount.Clone() as SPProcessIdentity;
						});
						flag = false;
					}
				}
			}
			if (flag)
			{
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstance_NonBuiltinAccount));
			}
		}
		Microsoft.Office.Server.Search.Administration.UnsafeNativeMethods.TraceLocalGroups();
		bool flag2 = false;
		if (DefaultIndexLocation == null || DefaultIndexLocation.Trim().Length == 0)
		{
			DefaultIndexLocation = Microsoft.Office.Server.Search.Administration.SearchApiFactory.CreateSearchApi(base.Server).DefaultInstallationIndexLocation;
			flag2 = true;
		}
		if (base.Status != SPObjectStatus.Provisioning)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759092u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceInstance: Changing Status from '{0}' to 'Provisioning'...", base.Status);
			base.Status = SPObjectStatus.Provisioning;
			flag2 = true;
		}
		if (flag2)
		{
			Update();
			flag2 = false;
		}
		service.Provision();
		if (SPServer.Local != base.Server)
		{
			throw new InvalidOperationException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncorrectServer), base.Server.Name));
		}
		for (int num = 0; num < 3; num++)
		{
			try
			{
				if (SPServer.LocalServerRole != SPServerRole.SingleServer)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(594827u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Provisioning SearchRuntimeServiceInstance as part of SearchServiceInstance.Provision()");
					SearchRuntimeServiceInstance.Local.Provision();
					break;
				}
			}
			catch (SqlException ex)
			{
				if (ex.Number == 1205)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(8266905u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "Encountered SQL deadlock while trying to provision SearchRuntimeServiceInstance: {0}. Number of tries = {1}", ex, num);
					Thread.Sleep(2000);
					continue;
				}
				throw;
			}
			catch (Exception ex2)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(594828u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "Failed while trying to provision SearchRuntimeServiceInstance: {0}. Number of tries = {1}", ex2, num);
				break;
			}
		}
		Stop();
		string username = service.ProcessIdentity.Username;
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759093u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Provisioning Microsoft Search Server with Windows service account '{0}'.", username);
		new Microsoft.Search.Administration.Security.RegistryRoot("WSS_WPG", "WSS_ADMIN_WPG", "Software\\Microsoft\\Office Server\\16.0\\Search").EnsureACL(username);
		new Microsoft.Search.Administration.Security.ServiceRegistry("WSS_WPG", "WSS_ADMIN_WPG", "0FF1CE16-0200-0000-0000-000000000000").EnsureACL(username);
		new Microsoft.Search.Administration.Security.TasksFolder("WSS_WPG", "WSS_ADMIN_WPG").EnsureACL(username);
		new Microsoft.Search.Administration.Security.BinFolder("WSS_WPG", "WSS_ADMIN_WPG").EnsureACL(username);
		SPServer.GrantVssAccess(username);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759095u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Allow the service account FC over the default index location");
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759096u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Allow the service account FC over '{0}.", DefaultIndexLocation);
		DirectoryInfo directoryInfo = SPServer.CreateSecureDirectory(DefaultIndexLocation);
		new Microsoft.Search.Administration.Security.FileSystem("WSS_WPG", "WSS_ADMIN_WPG").EnsureACL(directoryInfo, username);
		SPWebService value = base.Farm.Services.GetValue<SPWebService>("");
		foreach (SPWebApplication webApplication in value.WebApplications)
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.EnsureFullReadAccess(webApplication, username);
		}
		base.Provision();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759097u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Configuring the Microsoft Search Server Windows service global properties & access list...");
		new Microsoft.Office.Server.Search.Administration.Gatherer(this, null, "WSS_WPG", "WSS_ADMIN_WPG").Provision();
		if (base.Status != SPObjectStatus.Online)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759344u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceInstance: Changing Status from '{0}' to 'Online'...", base.Status.ToString());
			base.Status = SPObjectStatus.Online;
			Update();
		}
		Microsoft.Office.Server.Search.Administration.UnsafeNativeMethods.TraceLocalGroups();
	}

	/// <summary>Stops the search service instance.</summary>
	public override void Unprovision()
	{
		SPObjectStatus status = base.Status;
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759345u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Unprovision this SearchServiceInstance. Status = '{0}'", base.Status.ToString());
		try
		{
			ThrowIfComponentsRunning();
			if (base.Status != SPObjectStatus.Unprovisioning)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759346u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Changing status of SearchServiceInstance to 'Unprovisioning'...");
				base.Status = SPObjectStatus.Unprovisioning;
				Update();
			}
			Microsoft.Office.Server.Search.Administration.IndexingScheduleJobDefinition jobDefinition = Microsoft.Office.Server.Search.Administration.IndexingScheduleJobDefinition.GetJobDefinition(base.Service as SearchService, base.Server);
			if (jobDefinition != null)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759347u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Deleting the scheduling job IndexingScheduleJobDefinition (id='{0}')...", jobDefinition.Id.ToString());
				jobDefinition.Delete();
			}
			if (SPServer.Local != base.Server)
			{
				throw new InvalidOperationException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncorrectServer), base.Server.Name));
			}
			try
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1369227u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Unprovisioning SearchRuntimeServiceInstance as part of SearchServiceInstance.Unprovision()");
				SearchRuntimeServiceInstance.Local.Unprovision();
			}
			catch (Exception ex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1369228u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Unprovisioning SearchRuntimeServiceInstance as part of SearchServiceInstance.Unprovision() failed. {0}", ex.ToString());
				throw;
			}
			base.Unprovision();
			if (base.Status != SPObjectStatus.Disabled)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759600u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SearchServiceInstance: Setting status to Disabled...");
				base.Status = SPObjectStatus.Disabled;
				Update();
			}
		}
		catch
		{
			try
			{
				if (base.Status != status)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759601u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Changing status of SearchServiceInstance back to '{0}'...", status.ToString());
					base.Status = status;
					Update();
				}
			}
			catch (Exception ex2)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759602u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Throwing original exception. *ignoring* this inner failure to set status back to '{0}'. {1}", status.ToString(), ex2.ToString());
			}
			throw;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759603u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "SearchServiceInstance::Unprovision - End.");
	}

	/// <summary>Deletes the search service instance.</summary>
	public override void Delete()
	{
		Microsoft.Office.Server.Search.Administration.IndexingScheduleJobDefinition jobDefinition = Microsoft.Office.Server.Search.Administration.IndexingScheduleJobDefinition.GetJobDefinition(base.Service as SearchService, base.Server);
		if (jobDefinition != null)
		{
			jobDefinition.Delete();
		}
		base.Delete();
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		if (SPServerRole.SingleServerFarm != serverRole)
		{
			return SPServerRole.Search == serverRole;
		}
		return true;
	}

	internal ReadOnlyCollection<CrawlComponent> GetLocalCrawlComponents(SearchServiceApplication application)
	{
		List<CrawlComponent> list = new List<CrawlComponent>();
		foreach (CrawlComponent item in (IEnumerable<CrawlComponent>)application.CrawlComponents)
		{
			if (item.Server == this)
			{
				list.Add(item);
			}
		}
		return new ReadOnlyCollection<CrawlComponent>(list);
	}

	internal ReadOnlyCollection<ISearchComponent> GetLocalSearchComponents(SearchServiceApplication application)
	{
		List<ISearchComponent> list = (from searchComponent in application.ActiveTopology.GetComponents()
			where searchComponent.ServerId.Equals(base.Server.Id)
			select searchComponent).ToList();
		return new ReadOnlyCollection<ISearchComponent>(list);
	}

	/// <summary>Provisions each application that uses this search service instance as an indexer.</summary>
	public void Synchronize()
	{
		try
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759605u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "synchronizing search service instance");
			Exception ex = null;
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsPostSetupConfigurationRunning())
			{
				return;
			}
			if (SPServer.Local != base.Server)
			{
				throw new InvalidOperationException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncorrectServer), base.Server.Name));
			}
			Microsoft.Office.Server.Search.Administration.UnsafeNativeMethods.TraceLocalGroups();
			if (base.Service.Status != SPObjectStatus.Online)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759606u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "The Office Search service is not Online ('{0}'); Skipping.", base.Service.Status);
				return;
			}
			base.Service.Provision();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759607u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Looking for the Microsoft Search Server data access service instance 'SearchDataAccessServiceInstance'.");
			Microsoft.Office.Server.Search.Administration.SearchDataAccessServiceInstance value = base.Server.ServiceInstances.GetValue<Microsoft.Office.Server.Search.Administration.SearchDataAccessServiceInstance>();
			if (null != value)
			{
				try
				{
					value.Synchronize(calledFromSearchServiceInstance: true);
				}
				catch (Exception ex2)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1719102002u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "failed to synchronize the search data access service: {0}", ex2);
					if (ex == null)
					{
						ex = ex2;
					}
				}
			}
			new Microsoft.Office.Server.Search.Administration.Gatherer(this, null, "WSS_WPG", "WSS_ADMIN_WPG").ProvisionGlobalProperties();
			try
			{
				Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.CleanupOrphanSystem(this);
			}
			catch (ThreadAbortException)
			{
			}
			catch (OutOfMemoryException)
			{
				throw;
			}
			catch (Exception ex5)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2461856u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Failed to Cleanup Orphan Systems. Will retry again later. Exception : {0}", ex5);
			}
			bool flag = false;
			foreach (SPServiceApplication searchApplication in SearchService.SearchApplications)
			{
				SearchServiceApplication searchServiceApplication = searchApplication.Clone() as SearchServiceApplication;
				if (searchServiceApplication == null)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151944u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Service application '{0}' is not a search service application. Skipping SearchServiceInstance synchronization.", searchApplication.Name);
					continue;
				}
				if (searchServiceApplication.ActiveRestoreIsRunning)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2151945u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Skipping SearchServiceInstance synchronization for search application : '{0}' since an active restore operation is running.", searchServiceApplication.Name);
					continue;
				}
				try
				{
					if (searchServiceApplication.Status != SPObjectStatus.Online)
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759608u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "skipping synchronization because application {0} is not Online", searchServiceApplication.Name);
						continue;
					}
					if (searchServiceApplication.SearchAdminDatabase == null || searchServiceApplication.SearchAdminDatabase.Status != SPObjectStatus.Online)
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759609u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "skipping synchronization for application {0} because the search admin database is not Online", searchServiceApplication.Name);
						continue;
					}
					try
					{
						SynchronizeAdminComponent(searchServiceApplication);
					}
					catch (Exception ex6)
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1719102003u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "failed to synchronize the admin component for application {0}: {1}", searchServiceApplication.DisplayName, ex6);
						if (ex == null)
						{
							ex = ex6;
						}
					}
					if (searchServiceApplication.AdminComponent.Initialized)
					{
						try
						{
							searchServiceApplication.SearchApi.GetConnectorProperty("collection");
						}
						catch (KeyNotFoundException)
						{
							try
							{
								searchServiceApplication.SearchApi.SetConnectorProperty("collection", "Microsoft.CrawlerFlow");
							}
							catch (Exception ex8)
							{
								Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(594829u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "failed to set default collection for application {0}: {1}", searchServiceApplication.DisplayName, ex8);
							}
						}
						catch (Exception ex9)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(594830u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "failed to get default collection for application {0}: {1}", searchServiceApplication.DisplayName, ex9);
						}
						try
						{
							SynchronizeCrawlComponents(searchServiceApplication);
						}
						catch (Exception ex10)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1719102004u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "failed to synchronize the crawl components for application {0}: {1}", searchServiceApplication.DisplayName, ex10);
							if (ex == null)
							{
								ex = ex10;
							}
						}
						try
						{
							Microsoft.Search.Administration.Security.CredentialManager.Refresh(searchServiceApplication);
						}
						catch (Exception ex11)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1719102007u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "failed to refresh the credential manager for application {0}: {1}", searchServiceApplication.DisplayName, ex11);
							if (ex == null)
							{
								ex = ex11;
							}
						}
					}
					if (!(searchServiceApplication.ActiveTopology is Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology))
					{
						throw new InvalidTopologyException("No active topology exists for : " + searchServiceApplication.DisplayName);
					}
					if (searchTopology.State == SearchTopologyState.Active)
					{
						try
						{
							SynchronizeLegacyAdministrationComponent(searchServiceApplication, searchTopology);
						}
						catch (Exception ex12)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1664320u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "Failed to synchronize legacy admin: {0}", ex12);
						}
					}
					else
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1664321u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Skipping legacy admin synchronize, because the system has a topology activation in progress");
					}
					if (searchServiceApplication.AdminComponent.Initialized && searchServiceApplication.AdminComponent.Server == this)
					{
						try
						{
							if (searchTopology.ComponentCount <= 0)
							{
								Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1664322u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Skipping Topology Synchronize.The active topology does not have any Components.");
							}
							else if (searchTopology.State == SearchTopologyState.Active)
							{
								searchTopology.Synchronize();
							}
							else
							{
								Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(594832u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Not performing search topology synchronize for application '{0}' with non-active topology '{1}'", searchServiceApplication.DisplayName, searchTopology);
							}
						}
						catch (Exception ex13)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(594833u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "Failed to synchronize Search Topology: {0}", ex13);
							if (ex == null)
							{
								ex = ex13;
							}
						}
						if (searchTopology.State == SearchTopologyState.Active)
						{
							try
							{
								searchTopology.RetryPendingRollback();
							}
							catch (Exception ex14)
							{
								Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446035u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "Topology Rollback failed. Will try again. Meanwhile, topology activation will not be possible: {0}", ex14);
								if (ex == null)
								{
									ex = ex14;
								}
							}
							try
							{
								Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.CleanupOrphanNodesInSystem(searchServiceApplication);
							}
							catch (Exception ex15)
							{
								Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446036u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "Failed to cleanup orphan nodes: {0}", ex15);
								if (ex == null)
								{
									ex = ex15;
								}
							}
						}
						try
						{
							searchServiceApplication.Synchronize();
						}
						catch (Exception ex16)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1719102008u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "failed to synchronize application {0}: {1}", searchServiceApplication.DisplayName, ex16);
							if (ex == null)
							{
								ex = ex16;
							}
						}
						try
						{
							foreach (CrawlStore item in (IEnumerable<CrawlStore>)searchServiceApplication.CrawlStores)
							{
								searchServiceApplication.SettingsSearchApi.SetConnectionString(item.Database.Id, item.Database.DatabaseConnectionString);
							}
						}
						catch (Exception ex17)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2455515u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "failed to set connection strings for application {0}: {1}", searchServiceApplication.DisplayName, ex17);
							if (ex == null)
							{
								ex = ex17;
							}
						}
						flag = true;
						if (SearchRuntimeService.GetService(base.Farm).PrimaryHostURL == null)
						{
							Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3015298u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "There is no primary HostController set in the system.");
							Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3015299u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_PrimaryHostControllerUrlInvalid);
						}
					}
					AnalyticsServiceAdministration.ProvisionServiceInstance(searchServiceApplication);
				}
				catch (Exception ex18)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759856u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "failed to synchronize the search service instance for application {0}: {1}", searchServiceApplication.DisplayName, ex18);
					Microsoft.Office.Server.Diagnostics.ULS.SendMappedEventTag(1702442858u, Microsoft.Office.Server.Diagnostics.ULSEvent.eventSearchAdminComponentFailed, searchServiceApplication.DisplayName, ex18.ToString());
					if (ex == null)
					{
						ex = ex18;
					}
				}
			}
			try
			{
				if (SearchRuntimeServiceInstance.Local.PrimaryHostController)
				{
					SearchRuntimeService service = SearchRuntimeService.GetService(SPFarm.Local);
					if (service.PrimaryRepositoryVersion != SearchRuntimeServiceInstance.Local.RepositoryVersion && SearchRuntimeServiceInstance.Local.RepositoryVersion != -1)
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2199700u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "SharePoint Search HostController primary repository version update detected.");
						service.PrimaryRepositoryVersion = SearchRuntimeServiceInstance.Local.RepositoryVersion;
						service.Update();
					}
				}
			}
			catch (ThreadAbortException)
			{
			}
			catch (OutOfMemoryException)
			{
				throw;
			}
			catch (Exception ex21)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2199701u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "Failed to update hostcontroller primary repository  version: {0}", ex21);
				if (ex == null)
				{
					ex = ex21;
				}
			}
			if (SearchService != null)
			{
				AnalyticsServiceAdministration.UnProvisionStaleFileShares(SearchService.SearchApplications);
			}
			if (flag)
			{
				try
				{
					Microsoft.Office.Server.Search.Administration.IndexingScheduleJobDefinition.EnsureJobDefinition(this);
				}
				catch (Exception ex22)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1719102009u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "failed to create the indexing schedule job: {0}", ex22);
					if (ex == null)
					{
						ex = ex22;
					}
				}
				try
				{
					EnsureSearchSQMTimerJob();
				}
				catch (Exception ex23)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1394626u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "failed to ensure Search SQM reporting timer job: {0}", ex23);
					if (ex == null)
					{
						ex = ex23;
					}
				}
			}
			if (ex != null)
			{
				throw PreserveStackTrace(ex);
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759858u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Done synchronizing SearchServiceInstance.");
		}
		catch (COMException ex24)
		{
			if (ex24.ErrorCode == -2147023827)
			{
				throw new COMException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServerPasswordExpired), ex24.ErrorCode);
			}
			throw;
		}
	}

	private Exception PreserveStackTrace(Exception exception)
	{
		return exception;
	}

	internal static SearchServiceInstance GetInstance(string serverName)
	{
		if (string.IsNullOrEmpty(serverName))
		{
			return null;
		}
		SPServer value = SPFarm.Local.Servers.GetValue<SPServer>(serverName);
		if (value == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759860u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "unable to find a search service instance for server {0}", serverName);
			return null;
		}
		return value.ServiceInstances.GetValue<SearchServiceInstance>("");
	}

	internal static SearchServiceInstance GetInstance(Guid serverId)
	{
		if (serverId == Guid.Empty)
		{
			return null;
		}
		SPServer value = SPFarm.Local.Servers.GetValue<SPServer>(serverId);
		if (value == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1717922866u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "unable to find a search service instance for server {0}", serverId);
			return null;
		}
		return value.ServiceInstances.GetValue<SearchServiceInstance>("");
	}

	internal static void AddIncompatibleDatabasesForComponent(SearchDatabase database, TriState state, ref Dictionary<SearchDatabase, TriState> incompatibleDatabaseDictionary)
	{
		if (incompatibleDatabaseDictionary == null)
		{
			incompatibleDatabaseDictionary = new Dictionary<SearchDatabase, TriState>();
		}
		if (!incompatibleDatabaseDictionary.ContainsKey(database))
		{
			incompatibleDatabaseDictionary.Add(database, state);
		}
	}

	internal void SynchronizeLegacyAdministrationComponent(SearchServiceApplication ssa, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology activeTopology)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1664324u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Synchronizing legacy admin");
		if (ssa.SystemManagerLocations == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2238354u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Skipping legacy admin sync as there is no system manager location set");
			return;
		}
		IEnumerable<Microsoft.Office.Server.Search.Administration.Topology.AdminComponent> source = activeTopology.GetComponents().OfType<Microsoft.Office.Server.Search.Administration.Topology.AdminComponent>();
		if (source.Count() <= 0)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1664325u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Skipping legacy admin sync as there is no admin components in the active topology");
			return;
		}
		if (!source.Any((Microsoft.Office.Server.Search.Administration.Topology.AdminComponent x) => x.ServerId == base.Server.Id))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1664326u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Skipping legacy admin sync as there is no admin component running in this server");
			return;
		}
		SystemClient primarySystemManager = ssa.GetSystemClient();
		Microsoft.Office.Server.Search.Administration.Topology.AdminComponent adminComponent;
		try
		{
			adminComponent = source.FirstOrDefault((Microsoft.Office.Server.Search.Administration.Topology.AdminComponent x) => string.Equals(x.Name, primarySystemManager.NodeName, StringComparison.OrdinalIgnoreCase));
			if (adminComponent == null)
			{
				throw new InvalidOperationException("Could not find primary Admin component");
			}
		}
		finally
		{
			if (primarySystemManager != null)
			{
				((IDisposable)primarySystemManager).Dispose();
			}
		}
		if (base.Server.Id != adminComponent.ServerId)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1664327u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Skipping legacy admin sync as primary admin is NOT in this server");
			return;
		}
		AdminComponent adminComponent2 = ssa.AdminComponent;
		if (adminComponent2.ServerId == adminComponent.ServerId)
		{
			if (!adminComponent2.IsSearchAdminWebServiceInstanceRunning(SPServer.Local))
			{
				try
				{
					adminComponent2.EnsureAdminServiceInstance(SPServer.Local);
				}
				catch (InvalidOperationException)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1664328u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "SyncAdmin : SearchAdminWebServiceInstance could not be started in box : {0}", SPServer.Local.Name);
					throw;
				}
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1664329u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Skipping legacy admin sync as the legacy admin and primary admin are in the same server");
			return;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1664330u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Legacy admin not in the same server as primary admin. Moving legacy admin component from [{0}] to [{1}] where primary admin component is running", adminComponent2.ServerName, adminComponent.ServerName);
		if (!string.IsNullOrEmpty(adminComponent2.ServerName) && !Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.IsServerAlive(adminComponent2.ServerName))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2220229u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "The server {0} which had the legacy admin is not reachable.", adminComponent2.ServerName);
			ssa.SettingsSearchApi.ReportAdminComponentState(null, Guid.Empty, null, settingsInRegistry: true);
		}
		adminComponent2.RequestMove(this, DefaultIndexLocation);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1664331u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Legacy admin moved to server {0} sucessfully.", adminComponent.ServerName);
	}

	private bool ValidateBackwardsCompatibilityCheck(SearchComponent component, SearchServiceApplication application, ref Dictionary<SearchDatabase, TriState> incompatibleDatabaseDictionary)
	{
		bool flag = true;
		_ = component.ComponentRole;
		try
		{
			SearchAdminDatabase searchAdminDatabase = application.SearchAdminDatabase;
			if (searchAdminDatabase != null)
			{
				lock (CompatibilityCheckLock)
				{
					compatibilityCheckForComponent = component;
				}
				TriState isBackwardsCompatible = searchAdminDatabase.IsBackwardsCompatible;
				if (isBackwardsCompatible != TriState.True)
				{
					flag = false;
					AddIncompatibleDatabasesForComponent(searchAdminDatabase, isBackwardsCompatible, ref incompatibleDatabaseDictionary);
				}
			}
			foreach (LinksStore item in (IEnumerable<LinksStore>)application.LinksStores)
			{
				SearchLinksDatabase database = item.Database;
				if (database != null)
				{
					lock (CompatibilityCheckLock)
					{
						compatibilityCheckForComponent = component;
					}
					TriState isBackwardsCompatible2 = database.IsBackwardsCompatible;
					if (isBackwardsCompatible2 != TriState.True)
					{
						flag = false;
						AddIncompatibleDatabasesForComponent(database, isBackwardsCompatible2, ref incompatibleDatabaseDictionary);
					}
				}
			}
			foreach (AnalyticsReportingStore item2 in (IEnumerable<AnalyticsReportingStore>)application.AnalyticsReportingStores)
			{
				SearchAnalyticsReportingDatabase database2 = item2.Database;
				if (database2 != null)
				{
					lock (CompatibilityCheckLock)
					{
						compatibilityCheckForComponent = component;
					}
					TriState isBackwardsCompatible3 = database2.IsBackwardsCompatible;
					if (isBackwardsCompatible3 != TriState.True)
					{
						flag = false;
						AddIncompatibleDatabasesForComponent(database2, isBackwardsCompatible3, ref incompatibleDatabaseDictionary);
					}
				}
			}
			if (flag)
			{
				foreach (CrawlStore item3 in (IEnumerable<CrawlStore>)application.CrawlStores)
				{
					SearchGathererDatabase database3 = item3.Database;
					if (database3 != null)
					{
						lock (CompatibilityCheckLock)
						{
							compatibilityCheckForComponent = component;
						}
						TriState isBackwardsCompatible4 = database3.IsBackwardsCompatible;
						if (isBackwardsCompatible4 != TriState.True)
						{
							flag = false;
							AddIncompatibleDatabasesForComponent(database3, isBackwardsCompatible4, ref incompatibleDatabaseDictionary);
						}
					}
				}
			}
		}
		finally
		{
			lock (CompatibilityCheckLock)
			{
				if (compatibilityCheckForComponent != null)
				{
					compatibilityCheckForComponent = null;
				}
			}
		}
		return flag;
	}

	private void SynchronizeAdminComponent(SearchServiceApplication application)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684759861u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "synchronizing admin component for application {0} (desired server {1}, server {2})", application.Name, (application.AdminComponent.DesiredServer == null) ? "[none]" : application.AdminComponent.DesiredServer.Server.Name, (application.AdminComponent.Server == null) ? "[none]" : application.AdminComponent.Server.Server.Name);
		bool flag = application.AdminComponent.DesiredServer != null && application.AdminComponent.DesiredServer == this;
		bool flag2 = application.AdminComponent.Server != null && application.AdminComponent.Server == this;
		if (flag2 && !string.Equals(SPServer.Local.Name, application.AdminComponent.ServerNameInTable, StringComparison.OrdinalIgnoreCase))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1717922867u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Refreshing admin component name from {0} to {1}", application.AdminComponent.ServerNameInTable, SPServer.Local.Name);
			application.SearchApi.SetAdminComponentServerName(SPServer.Local.Name);
		}
		if (!flag && !flag2)
		{
			return;
		}
		if (!flag && flag2)
		{
			application.SearchApi.RemoveApp(Microsoft.Office.Server.Search.Administration.SearchApi.MakeAdminComponentName(application), application.AdminComponent.IndexLocation);
			application.AdminComponent.Initialized = false;
			return;
		}
		bool flag3 = false;
		Dictionary<SearchDatabase, TriState> incompatibleDatabaseDictionary = null;
		if (!ValidateBackwardsCompatibilityCheck(application.AdminComponent, application, ref incompatibleDatabaseDictionary))
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.HandleLoggingForCompatibilityMismatch(application, application.AdminComponent, incompatibleDatabaseDictionary, SPServer.Local.Name);
		}
		else if (!flag || !flag2)
		{
			bool flag4 = application.AdminComponent.Initialized;
			if (flag4 && application.AdminComponent.Server == null)
			{
				application.AdminComponent.Initialized = false;
				flag4 = false;
			}
			if (!flag4)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684760114u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "creating gatherer application for the admin component");
				Microsoft.Office.Server.Search.Administration.SearchApi searchApi = Microsoft.Office.Server.Search.Administration.SearchApiFactory.CreateSearchApi(base.Server, application);
				searchApi.AddApp(application.AdminComponent.ComponentRole, application.AdminComponent.SettingsInRegistry, 0, application.AdminComponent.DesiredIndexLocation, master: false, Guid.Empty);
				searchApi.MountApp(application.AdminComponent.Name);
				application.AdminComponent.Initialized = true;
			}
		}
	}

	private void SynchronizeCrawlComponents(SearchServiceApplication application)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684760369u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "synchronizing crawl components for application {0}", application.Name);
		Exception ex = null;
		Microsoft.Office.Server.Search.Administration.SearchApi searchApi = Microsoft.Office.Server.Search.Administration.SearchApiFactory.CreateSearchApi(base.Server, application);
		bool flag = false;
		bool flag2 = false;
		ReadOnlyCollection<CrawlComponent> localCrawlComponents = GetLocalCrawlComponents(application);
		foreach (CrawlComponent item in localCrawlComponents)
		{
			try
			{
				if (!flag2)
				{
					Dictionary<SearchDatabase, TriState> incompatibleDatabaseDictionary = null;
					flag2 = ValidateBackwardsCompatibilityCheck(item, application, ref incompatibleDatabaseDictionary);
					if (!flag2)
					{
						Microsoft.Office.Server.Search.Administration.SearchAdminUtils.HandleLoggingForCompatibilityMismatch(application, item, incompatibleDatabaseDictionary, SPServer.Local.Name);
						return;
					}
				}
				if (!string.Equals(SPServer.Local.Name, item.ServerNameInTable, StringComparison.OrdinalIgnoreCase))
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1717922869u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Refreshing crawl component name from {0} to {1}", item.ServerNameInTable, SPServer.Local.Name);
					application.SettingsSearchApi.SetCrawlComponentServerName(item.Id, SPServer.Local.Name);
				}
				if (item.DesiredState == CrawlComponentState.Ready && item.State == CrawlComponentState.Uninitialized)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684760370u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "creating gatherer application for crawl component {0}", item.Name);
					searchApi.RemoveApp(item.Name, item.IndexLocation);
					try
					{
						searchApi.AddApp(ComponentRole.Crawl, settingInRegistry: true, item.Number, item.IndexLocation, item.Master, Guid.Empty);
					}
					catch (DirectoryNotFoundException ex2)
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendMappedEventTag(1714972723u, Microsoft.Office.Server.Diagnostics.ULSEvent.eventSearchComponentInvalidIndexPath, item.Name, application.DisplayName, ex2.Message);
						item.SetState(CrawlComponentState.Uninitialized);
						throw;
					}
					catch (UnauthorizedAccessException)
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendMappedEventTag(1714972724u, Microsoft.Office.Server.Diagnostics.ULSEvent.eventSearchComponentIndexPathUnauthorized, item.Name, application.DisplayName, item.IndexLocation);
						item.SetState(CrawlComponentState.Uninitialized);
						throw;
					}
					catch (Exception)
					{
						item.SetState(CrawlComponentState.Uninitialized);
						throw;
					}
					item.SetState(CrawlComponentState.Ready);
					searchApi.MountApp(item.Name);
				}
				if (item.State != CrawlComponentState.Uninitialized && item.State != CrawlComponentState.DisableForRemove && item.DesiredState == CrawlComponentState.Uninitialized)
				{
					application.SearchApi.DisableCrawlComponent((uint)item.Number);
				}
				if (item.DesiredState == CrawlComponentState.Uninitialized)
				{
					searchApi.RemoveApp(item.Name, item.IndexLocation);
					item.SetState(CrawlComponentState.Uninitialized);
					continue;
				}
				if (flag && item.State != CrawlComponentState.Inactive)
				{
					searchApi.DismountApp(item.Name);
				}
				else if (!flag && item.State == CrawlComponentState.Inactive)
				{
					searchApi.MountApp(item.Name);
				}
				item.ShareTempPath();
				item.VerifyLocalStoragePath();
			}
			catch (Exception ex5)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1684760371u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Monitorable, "synchronization of crawl component {0} for application {1} failed with exception {2}", item.Name, application.DisplayName, ex5.ToString());
				if (ex == null)
				{
					ex = ex5;
				}
			}
		}
		if (ex != null)
		{
			throw ex;
		}
	}

	private void EnsureSearchSQMTimerJob()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1394627u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Ensure Search SQM Timer Job existence");
		SearchService service = base.Service as SearchService;
		Microsoft.Office.Server.Search.Administration.SearchSQMTimerJobDefinition.EnsureJobExistence(service);
	}

	private void ThrowIfComponentsRunning()
	{
		foreach (SPServiceApplication searchApplication in SearchService.SearchApplications)
		{
			SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
			if (searchServiceApplication == null)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1369225u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "SPServiceApplication instance is null or it cannot be converted to SearchServiceApplication type.");
			}
			else if (GetLocalSearchComponents(searchServiceApplication).Count > 0)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1369226u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Invalid search instance unprovisioning: Application '{0}' still has one or more running search components on server '{1}'", searchServiceApplication.Name, base.Server.Name);
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_InvalidSearchInstanceUnprovisioning), new object[3]
				{
					searchServiceApplication.Name,
					"in search service instance",
					base.Server.Name
				}));
			}
		}
	}
}

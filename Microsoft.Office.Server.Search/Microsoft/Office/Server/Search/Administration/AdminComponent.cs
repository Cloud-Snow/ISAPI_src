using System;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class AdminComponent : SearchComponent
{
	private string indexLocation;

	private Guid desiredServerId;

	private string desiredIndexLocation;

	private Microsoft.Office.Server.Search.Administration.AdminComponentSummaryState summaryState;

	internal Microsoft.Office.Server.Search.Administration.AdminComponentSummaryState SummaryState
	{
		get
		{
			summaryState = Microsoft.Office.Server.Search.Administration.AdminComponentSummaryState.Online;
			if (!Initialized)
			{
				if (desiredServerId != Guid.Empty)
				{
					summaryState = Microsoft.Office.Server.Search.Administration.AdminComponentSummaryState.Initializing;
				}
				else
				{
					summaryState = Microsoft.Office.Server.Search.Administration.AdminComponentSummaryState.NotResponding;
				}
			}
			return summaryState;
		}
	}

	public string IndexLocation
	{
		get
		{
			EnsureRefresh();
			return indexLocation;
		}
	}

	public bool Initialized
	{
		get
		{
			EnsureRefresh();
			return base.ServerId != Guid.Empty;
		}
		internal set
		{
			bool flag = value != Initialized;
			ULSTraceLevel level = (flag ? ULSTraceLevel.Medium : ULSTraceLevel.VerboseEx);
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Admin, level))
			{
				ULS.SendTraceTag(1684680760u, ULSCat.msoulscat_SEARCH_Admin, level, "{0}: setting initialized to {1}", Context, value);
			}
			if (flag)
			{
				if (value)
				{
					base.SearchApplication.SettingsSearchApi.ReportAdminComponentState(DesiredServerName, desiredServerId, desiredIndexLocation, settingsInRegistry: true);
					RefreshServerId(desiredServerId);
					indexLocation = desiredIndexLocation;
				}
				else
				{
					base.SearchApplication.SettingsSearchApi.ReportAdminComponentState(null, Guid.Empty, null, settingsInRegistry: true);
				}
			}
		}
	}

	internal string DesiredServerName
	{
		get
		{
			EnsureRefresh();
			SPServer sPServer = GetSPServer(desiredServerId);
			if (sPServer == null)
			{
				return null;
			}
			return sPServer.Name;
		}
	}

	internal Guid DesiredServerId
	{
		get
		{
			EnsureRefresh();
			return desiredServerId;
		}
	}

	internal SearchServiceInstance DesiredServer
	{
		get
		{
			EnsureRefresh();
			return GetSearchServiceInstance(desiredServerId);
		}
	}

	internal string DesiredIndexLocation
	{
		get
		{
			EnsureRefresh();
			return desiredIndexLocation;
		}
	}

	internal override ComponentRole ComponentRole => ComponentRole.Admin;

	private string Context
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(base.SearchApplication.DisplayName);
			stringBuilder.Append(", ");
			stringBuilder.Append(base.Name);
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose))
			{
				stringBuilder.Append(" (as ");
				stringBuilder.Append(WindowsIdentity.GetCurrent().Name);
				stringBuilder.Append(")");
			}
			return stringBuilder.ToString();
		}
	}

	public void RequestMove(SearchServiceInstance serviceInstance, string indexLocation)
	{
		if (serviceInstance == null || serviceInstance.Server == null)
		{
			throw new ArgumentNullException("serviceInstance");
		}
		if (string.IsNullOrEmpty(indexLocation))
		{
			throw new ArgumentNullException("indexLocation");
		}
		if (serviceInstance.Status != SPObjectStatus.Online)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstanceNoOnline));
		}
		EnsureAdminServiceInstance(serviceInstance.Server);
		application.SettingsSearchApi.UpdateAdminComponent(serviceInstance.Server.Name, serviceInstance.Server.Id, indexLocation, null);
	}

	public void Move(SearchServiceInstance serviceInstance, string indexLocation)
	{
		if (serviceInstance == null || serviceInstance.Server == null)
		{
			throw new ArgumentNullException("serviceInstance");
		}
		RequestMove(serviceInstance, indexLocation);
		if (!application.SettingsSearchApi.WaitForAdminComponentChange(serviceInstance.Server.Id, indexLocation))
		{
			throw new OperationCanceledException("Admin component was moved to another server.");
		}
	}

	internal AdminComponent(SearchServiceApplication application)
		: base(application)
	{
		EnsureRefresh();
	}

	internal static string MakeTemporaryIndexLocationPath(string indexLocation, string applicationGuid)
	{
		return Path.Combine(indexLocation, applicationGuid) + "-temp";
	}

	protected override void Refresh()
	{
		Microsoft.Office.Server.Search.Administration.SearchApi.AdminComponentInfo adminComponent = application.SettingsSearchApi.GetAdminComponent();
		Refresh(adminComponent);
	}

	private void Refresh(Microsoft.Office.Server.Search.Administration.SearchApi.AdminComponentInfo aci)
	{
		indexLocation = aci.localStoragePath;
		desiredIndexLocation = aci.desiredLocalStoragePath;
		RefreshServerNameInTable(aci.serverName);
		RefreshName(Microsoft.Office.Server.Search.Administration.SearchApi.MakeAdminComponentName(application));
		RefreshSettingsInRegistry(aci.settingsInRegistry);
		if (aci.serverId == Guid.Empty)
		{
			if (!string.IsNullOrEmpty(aci.serverName))
			{
				SPServer value = base.SearchApplication.Farm.Servers.GetValue<SPServer>(aci.serverName);
				if (value == null)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoServer), new object[1] { aci.serverName }));
				}
				ULS.SendTraceTag(1717922616u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "setting server id of admin component server {0} to {1}", aci.serverName, value.Id);
				base.SearchApplication.SettingsSearchApi.SetAdminComponentServerId(value.Id);
				RefreshServerId(value.Id);
			}
		}
		else
		{
			RefreshServerId(aci.serverId);
		}
		if (aci.desiredServerId == Guid.Empty)
		{
			if (!string.IsNullOrEmpty(aci.desiredServerName))
			{
				SPServer value2 = base.SearchApplication.Farm.Servers.GetValue<SPServer>(aci.desiredServerName);
				if (value2 == null)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoServer), new object[1] { aci.desiredServerName }));
				}
				ULS.SendTraceTag(1718052912u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "setting desired server id of admin component server {0} to {1}", aci.desiredServerName, value2.Id);
				base.SearchApplication.SettingsSearchApi.SetAdminComponentDesiredServerId(value2.Id);
				desiredServerId = value2.Id;
			}
		}
		else
		{
			desiredServerId = aci.desiredServerId;
		}
	}

	internal void EnsureAdminServiceInstance(SPServer server)
	{
		SearchAdminWebServiceInstance value = server.ServiceInstances.GetValue<SearchAdminWebServiceInstance>();
		if (value == null)
		{
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebServiceInstanceDoesNotExist), new object[1] { server.Address });
			throw new InvalidOperationException(message);
		}
		if (value.Status != SPObjectStatus.Online)
		{
			try
			{
				SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition = new SPServiceInstanceJobDefinition(value, provision: true);
				sPServiceInstanceJobDefinition.Update(ensure: true);
			}
			catch (SecurityException)
			{
				string message2 = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebServiceInstanceIsOffline), new object[1] { server.Name });
				throw new InvalidOperationException(message2);
			}
		}
	}

	internal bool IsSearchAdminWebServiceInstanceRunning(SPServer server)
	{
		SearchAdminWebServiceInstance value = server.ServiceInstances.GetValue<SearchAdminWebServiceInstance>();
		if (value == null)
		{
			return false;
		}
		return value.Status == SPObjectStatus.Online;
	}
}

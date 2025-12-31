using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using Microsoft.Ceres.CoreServices.Services.SystemManager;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class SearchTopology : ISearchTopology
{
	private ITopologyConfiguration settings;

	private readonly Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager;

	private Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo activationInfo;

	private Microsoft.Office.Server.Search.Administration.Topology.RepartitionInfo repartInfo;

	internal static readonly object StaticMutex = new object();

	public Guid TopologyId { get; internal set; }

	public DateTime CreationDate { get; internal set; }

	internal List<Component> Components { get; set; }

	internal ITenantDatabaseRepository TenantDatabaseRepository { get; set; }

	internal ITopologyConfiguration Settings
	{
		get
		{
			if (settings == null)
			{
				settings = GetSettings(manager.SearchApplicationAccessor);
			}
			return settings;
		}
		set
		{
			settings = value;
		}
	}

	public bool QueryGraph
	{
		get
		{
			return manager.SearchApplicationAccessor.QueryGraph;
		}
		set
		{
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
			{
				manager.SearchApplicationAccessor.QueryGraph = value;
				return;
			}
			throw new UnsupportedFeatureException("QueryGraph is not supported in on-prem configuration.");
		}
	}

	public SearchTopologyState State { get; internal set; }

	public int ComponentCount => Components.Count;

	internal SearchTopology(Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager manager)
	{
		this.manager = manager;
		CreationDate = DateTime.Now;
		State = SearchTopologyState.Inactive;
		Components = new List<Component>();
	}

	public void Delete()
	{
		RefreshState();
		ValidateSku();
		DeleteWithoutSkuValidation();
	}

	internal void DeleteWithoutSkuValidation()
	{
		ThrowIfTopologyInNotModifiableState();
		StoreWithoutSkuValidation();
		manager.Storage.DeleteTopology(this);
	}

	[Obsolete("Avoid calling this method.")]
	public void Synchronize()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1664332u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Synchronizing Search Topology for application '{0}' with active topology '{1}'", manager.SearchApplication.DisplayName, this);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1861538u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.VerboseEx, "Search Topology Synchronize - Trying to acquire lock [SearchTopology.StaticMutex]");
		lock (StaticMutex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1861539u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.VerboseEx, "Search Topology Synchronize - Got the lock [SearchTopology.StaticMutex]");
			RefreshState();
			if (State != SearchTopologyState.Active)
			{
				Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437967u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_TopologySynchronizeFailed, TopologyId.ToString(), manager.SearchApplication.Name + " " + manager.SearchApplication.Id.ToString(), "Cannot synchronize non-activated topology.");
				throw new InvalidOperationException("Cannot synchronize non-activated topology.");
			}
			ActivateComponents(null);
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1861568u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.VerboseEx, "Search Topology Synchronize - Released the lock [SearchTopology.StaticMutex]");
	}

	public void Activate()
	{
		RefreshState();
		ValidateSku();
		ThrowIfSearchServiceApplicationIsPaused();
		ActivateSilently();
	}

	internal void ActivateSilently()
	{
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition sharepointJob = InternalBeginActivateSilently();
		sharepointJob.WaitForSharepointJob();
		RefreshTopologyStateWithRetries();
		if (State == SearchTopologyState.Inactive)
		{
			throw new SearchTopologyActivationException("Topology activation failed. " + Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData.GetInstance(manager.SearchApplication).Message);
		}
		if (State == SearchTopologyState.Activating)
		{
			throw new SearchTopologyActivationException("Topology activation job died prematurely.");
		}
	}

	private void RefreshTopologyStateWithRetries()
	{
		if (!global::SharepointJobUtilities.RunOperationWithReties("Refresh topology state", RefreshTopologyState, TimeSpan.FromMinutes(5.0), TimeSpan.FromSeconds(30.0)))
		{
			throw new SearchTopologyActivationException("Topology activation finished. Due to some connectivity issue with the database, we are unable to get the updated status.");
		}
	}

	private bool RefreshTopologyState()
	{
		bool result = true;
		try
		{
			RefreshState();
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception ex3)
		{
			result = false;
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2472071u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Unable to fetch the Topology state from DB. Will retrying again. Exception {0}", ex3);
		}
		return result;
	}

	public void BeginActivate()
	{
		ValidateSku();
		BeginActivateSilently();
	}

	internal void BeginActivateSilently()
	{
		InternalBeginActivateSilently();
	}

	private Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition InternalBeginActivateSilently()
	{
		ThrowIfTopologyInNotModifiableState();
		StoreWithoutSkuValidation();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2101708u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Validating topology before activation");
		Validate();
		StoreWithoutSkuValidation();
		if (manager.SearchApplication.RestoreIsRunning || manager.SearchApplication.BackupIsRunning)
		{
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437969u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_TopologyActivationFailed, TopologyId.ToString(), manager.SearchApplication.Name + " " + manager.SearchApplication.Id.ToString(), "A backup or restore operation is in progress.");
			throw new InvalidTopologyOperationException($"SearchServiceApplication '{manager.SearchApplication.Name}' is in restore/backup state. Topology Activation is not possible in this state.");
		}
		if (manager.IsTopologyActivationInProgress)
		{
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437970u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_TopologyActivationFailed, TopologyId.ToString(), manager.SearchApplication.Name + " " + manager.SearchApplication.Id.ToString(), "One of the Topology is in an Activating mode. Cannot start Activation of another topology now.");
			throw new InvalidTopologyOperationException("One of the Topology is in an Activating mode. Cannot start Activation of another topology now.");
		}
		if (manager.IsRollbackPending())
		{
			throw new SearchTopologyActivationException("Rollback prending due to the last activation failure. Cannot start Activation of another topology now.");
		}
		if (manager.IsRemoveAllNodesInProgress)
		{
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437971u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_TopologyActivationFailed, TopologyId.ToString(), manager.SearchApplication.Name + " " + manager.SearchApplication.Id.ToString(), "Remove All Nodes is in progress. Cannot start Activation of another topology now.");
			throw new InvalidOperationException("Remove All Nodes is in progress. Cannot start Activation of another topology now.");
		}
		IEnumerable<Component> diff = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.GetDiff(this, manager.ActiveTopology);
		IEnumerable<string> enumerable = diff.Select((Component x) => x.ServerName).Distinct();
		foreach (string item in enumerable)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2101709u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Checking for required services on server {0} to ensure components can be deployed in this box", item);
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.StartSearchServiceInstanceOnServer(item);
			if (!Microsoft.Office.Server.Search.Administration.Topology.ApplicationAdminLayer.IsHostControllerRunningOnServer(item))
			{
				Microsoft.Office.Server.Search.Administration.Topology.ApplicationAdminLayer.StartHostControllerOnServer(item, force: true);
				if (!Microsoft.Office.Server.Search.Administration.Topology.ApplicationAdminLayer.IsHostControllerRunningOnServer(item))
				{
					Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437972u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_TopologyActivationFailed, TopologyId.ToString(), manager.SearchApplication.Name + " " + manager.SearchApplication.Id.ToString(), "Could not connect to the HostController service on server " + item + " Topology Activation could not be started.");
					throw new InvalidTopologyException("Could not connect to the HostController service on server " + item + " Topology Activation could not be started.");
				}
			}
		}
		Microsoft.Office.Server.Search.Administration.AdminComponent adminComponent = manager.SearchApplication.AdminComponent;
		SPServer server = ((adminComponent.Server != null) ? adminComponent.Server.Server : SPServer.Local);
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition searchTopologyActivationJobDefinition = new Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition(manager.SearchApplication, server, TopologyId);
		searchTopologyActivationJobDefinition.RunNow();
		return searchTopologyActivationJobDefinition;
	}

	internal void RefreshState()
	{
		if (TopologyId != Guid.Empty)
		{
			State = manager.GetTopology(TopologyId).State;
		}
	}

	public void Store()
	{
		RefreshState();
		ValidateSku();
		StoreWithoutSkuValidation();
	}

	internal void StoreWithoutSkuValidation()
	{
		ThrowIfTopologyInNotModifiableState();
		manager.Storage.StoreTopology(this);
	}

	internal void RunActivate()
	{
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology = null;
		activationInfo = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo.GetInstance(manager.SearchApplication);
		repartInfo = Microsoft.Office.Server.Search.Administration.Topology.RepartitionInfo.GetInstance(manager.SearchApplication);
		try
		{
			activationInfo.SetActivationMarker(SearchTopologyActivationMarkers.ActivationStarted);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1413458u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology Activation started. Topology ID : {0}", TopologyId);
			searchTopology = manager.Storage.GetActiveTopology();
			if (searchTopology == null)
			{
				throw new SearchTopologyActivationException("Topology activation failed. Unable to retrieve the active topology in the system.");
			}
			SaveTopologyActivationInfo(searchTopology);
			if (manager.SearchApplication.RestoreIsRunning || manager.SearchApplication.BackupIsRunning)
			{
				Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437973u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_TopologyActivationFailed, string.Concat(manager.SearchApplication.Id, " ", manager.SearchApplication.Name), "A backup or restore operation is in progress.", TopologyId.ToString());
				throw new InvalidTopologyOperationException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchTopology_CannotActivateWhileBackupOrRestore), manager.SearchApplication.Name));
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2472066u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology Activation started. Topology ID : {0}", TopologyId);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1413459u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Ensuring synchronization of topology is not running concurrently with activate");
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1861569u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.VerboseEx, "SearchTopologyActivation - Trying to acquire lock [SearchTopology.StaticMutex]");
			lock (StaticMutex)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1861570u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.VerboseEx, "SearchTopologyActivation - Got the lock [SearchTopology.StaticMutex]");
				manager.SetTopologyState(searchTopology, this, Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStateActions.Transition);
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1861571u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.VerboseEx, "SearchTopologyActivation - Released the lock [SearchTopology.StaticMutex]");
			ActivateComponents(searchTopology);
			manager.SetTopologyState(searchTopology, this, Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStateActions.Success);
		}
		catch (Exception ex)
		{
			if (activationInfo.ActivationFailurePoint >= SearchTopologyActivationMarkers.IndexRedistributeDataCommitReady)
			{
				manager.SetTopologyState(searchTopology, this, Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStateActions.Success);
				return;
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendExceptionTag(2472067u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, ex, "Topology activation failed.");
			manager.SetTopologyState(searchTopology, this, Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStateActions.Revert);
			throw;
		}
	}

	internal void RetryPendingRollback()
	{
		if (manager.IsTopologyActivationInProgress)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446039u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Topology - Rollback needed, but not possible now as there might be a topology activation in progress. Will Retry again.");
			return;
		}
		lock (StaticMutex)
		{
			Rollback();
		}
	}

	public void CancelTopologyActivation()
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2488197u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.VerboseEx, "CancelTopologyActivation Entered.");
		RefreshState();
		if (State != SearchTopologyState.Activating)
		{
			throw new InvalidOperationException("Topology is not in Activating state.");
		}
		activationInfo = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo.GetInstance(manager.SearchApplication);
		repartInfo = Microsoft.Office.Server.Search.Administration.Topology.RepartitionInfo.GetInstance(manager.SearchApplication);
		if (activationInfo.ActivationFailurePoint < SearchTopologyActivationMarkers.IndexRedistributeDataStarted)
		{
			throw new InvalidOperationException("Cancelling Topology Activation is only supported during index repartitioning stage which has not started yet. Please try again.");
		}
		if (activationInfo.ActivationFailurePoint > SearchTopologyActivationMarkers.IndexRedistributeDataStarted)
		{
			throw new InvalidOperationException("Cancelling Topology Activation is only supported during index repartitioning stage.");
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2488198u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "CancelTopologyActivation started.");
		repartInfo.SetCancelingRepartitioning();
		Thread.Sleep(15000);
		activationInfo = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo.GetInstance(manager.SearchApplication);
		if (activationInfo.ActivationFailurePoint == SearchTopologyActivationMarkers.IndexRedistributeDataCommitReady)
		{
			throw new InvalidOperationException("Cancelling Topology Activation is only supported during index repartitioning stage.");
		}
		IEnumerable<Component> source = Components.Where((Component component) => component.GetType() == typeof(IndexComponent));
		IEnumerable<Component> enumerable = source.Where((Component indexComponent) => indexComponent.Properties["IndexPartitionOrdinal"] == "0");
		foreach (Component item in enumerable)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2488199u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Killing index component {0} to restart.", item.Name);
			manager.Admin.RestartComponent(item);
		}
		while (manager.IsTopologyActivationInProgress)
		{
			Thread.Sleep(30000);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2488200u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "CancelTopologyActivation waiting until topology activation stops.");
		}
		RefreshState();
		if (State == SearchTopologyState.Active)
		{
			throw new SearchTopologyException("Topology activation cancel did not succeed.");
		}
	}

	internal void Rollback()
	{
		if (!manager.IsRollbackPending())
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446040u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Topology - Rollback not needed");
			return;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446041u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology - Rollback started");
		activationInfo = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo.GetInstance(manager.SearchApplication);
		if (activationInfo.ActivationFailurePoint == SearchTopologyActivationMarkers.ActivationStarted)
		{
			activationInfo.Clear();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2472068u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology - Rollback complete");
			return;
		}
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology = activationInfo.ActivatingTopology as Microsoft.Office.Server.Search.Administration.Topology.SearchTopology;
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology2 = activationInfo.PreviousTopology as Microsoft.Office.Server.Search.Administration.Topology.SearchTopology;
		if (searchTopology == null || searchTopology2 == null)
		{
			throw new InvalidOperationException("ActivatingTopology information could not be fetched from SearchTopologyActivationInfo.");
		}
		if (ComponentCount <= 0)
		{
			RollbackToCleanSystem(searchTopology);
		}
		else
		{
			try
			{
				if (!manager.Admin.Reconnect())
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2472069u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology - Rollback could not connect to Admin. Will have to retry later.");
					return;
				}
				if (activationInfo.ActivationFailurePoint == SearchTopologyActivationMarkers.AddComponentsStarted)
				{
					RollbackAddedComponents(searchTopology2, searchTopology);
				}
				else if (activationInfo.ActivationFailurePoint == SearchTopologyActivationMarkers.RedistributeDataStarted || activationInfo.ActivationFailurePoint == SearchTopologyActivationMarkers.IndexRedistributeDataStarted)
				{
					RollbackAddedComponents(searchTopology2, searchTopology);
					RollbackAnalyticsRedistributeData(searchTopology2, searchTopology);
				}
				else if (activationInfo.ActivationFailurePoint == SearchTopologyActivationMarkers.IndexRedistributeDataCommitReady || activationInfo.ActivationFailurePoint == SearchTopologyActivationMarkers.RemoveComponentsStarted)
				{
					RemoveComponentsFromPreviousTopology(searchTopology2, searchTopology);
				}
			}
			finally
			{
				manager.Admin.Disconnect();
			}
		}
		activationInfo.Clear();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2412678u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology - Rollback complete");
	}

	internal void ActivateComponents(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(594848u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Activating components. Previous topology: {0}  ---  New Topology: {1}", previousTopology, this);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			try
			{
				ActivateComponentsInner(previousTopology);
			}
			catch (ThreadAbortException)
			{
			}
			catch (OutOfMemoryException)
			{
				throw;
			}
			catch (Exception ex3)
			{
				if (previousTopology != null)
				{
					throw;
				}
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2495324u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Unexpected, "An error occurred during topology synchronize. Exception : {0}", ex3);
			}
			finally
			{
				manager.Admin.Disconnect();
			}
		});
	}

	private void ActivateComponentsInner(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology)
	{
		activationInfo = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo.GetInstance(manager.SearchApplication);
		SaveTopologyActivationInfo(previousTopology);
		IEnumerable<Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler> enumerable = manager.CreateTopologyHandlers();
		manager.Admin.Initialize(Components.OfType<AdminComponent>());
		Validate(previousTopology);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2412680u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology - Adding components");
		TopologyRollbackMarker(previousTopology, SearchTopologyActivationMarkers.AddComponentsStarted);
		List<Component> source = Components;
		if (previousTopology != null)
		{
			source = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.GetDiff(this, previousTopology).ToList();
		}
		List<Component> list = new List<Component>();
		foreach (Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler item in enumerable)
		{
			Type componentType = item.ComponentType;
			foreach (Component item2 in source.Where((Component x) => x.GetType() == componentType))
			{
				try
				{
					if (item.AddComponent(item2))
					{
						Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(919617u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Added component: {0}", item2);
						list.Add(item2);
					}
				}
				catch (Exception ex)
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446043u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Unable to Add Component {0} in server {1}. Exception : {2}", item2, item2.ServerName, ex);
					if (previousTopology != null)
					{
						throw;
					}
				}
			}
		}
		if (list.Count > 0)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(919618u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Added {0} components. Activating updates.", list.Count);
			foreach (Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler item3 in enumerable)
			{
				Type componentType2 = item3.ComponentType;
				item3.ReadyComponents(list.Where((Component x) => x.GetType() == componentType2));
			}
		}
		TopologyRollbackMarker(previousTopology, SearchTopologyActivationMarkers.RedistributeDataStarted);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2412683u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology - Calling RedistributeData Handlers");
		foreach (Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler item4 in enumerable)
		{
			item4.RedistributeData(previousTopology, this);
		}
		activationInfo = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo.GetInstance(manager.SearchApplication);
		TopologyRollbackMarker(previousTopology, SearchTopologyActivationMarkers.RemoveComponentsStarted);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2412684u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology - Calling ActivateTopology Handler");
		foreach (Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler item5 in enumerable)
		{
			item5.ActivateTopology(this);
		}
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.EnsureSearchQueryAndSiteSettingsServiceInstanceRunsOnHosts(source.OfType<AdminComponent>());
		try
		{
			RemoveComponentsFromPreviousTopology(previousTopology, this);
		}
		catch (Exception ex2)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446044u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology - Removing components from previous topology failed. It will be retried later by Rollback. Exception : {0}", ex2);
			return;
		}
		TopologyRollbackMarker(previousTopology, SearchTopologyActivationMarkers.None);
	}

	public void AddComponent(ISearchComponent component)
	{
		ValidateSku();
		AddComponentWithoutSkuValidation(component);
	}

	internal void AddComponentWithoutSkuValidation(ISearchComponent component)
	{
		ThrowIfTopologyInNotModifiableState();
		if (!(component is Component component2))
		{
			throw new NotSupportedException("Do not support other implementations than Component");
		}
		if (TopologyId != Guid.Empty)
		{
			component2.TopologyId = TopologyId;
		}
		if (component2.Name == null)
		{
			component2.Name = GenerateNextComponentName(component2.GetType());
		}
		Components.Add(component2);
	}

	public IEnumerable<ISearchComponent> GetComponents()
	{
		foreach (Component component in Components)
		{
			yield return component;
		}
	}

	public IEnumerable<ISearchComponent> GetExperimentalComponents()
	{
		return new List<ISearchComponent>();
	}

	public ISearchTopology Clone()
	{
		ValidateSku();
		return CloneWithoutSkuValidation();
	}

	internal ISearchTopology CloneWithoutSkuValidation()
	{
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology = new Microsoft.Office.Server.Search.Administration.Topology.SearchTopology(manager);
		foreach (Component component in Components)
		{
			searchTopology.AddComponentWithoutSkuValidation(component.Clone());
		}
		return searchTopology;
	}

	public void RemoveComponent(ISearchComponent component)
	{
		ValidateSku();
		RemoveComponentWithoutSkuValidation(component);
	}

	private void RemoveComponentWithoutSkuValidation(ISearchComponent component)
	{
		ThrowIfTopologyInNotModifiableState();
		Components.Remove((Component)component);
	}

	public void Validate()
	{
		Validate(null);
	}

	private void Validate(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology)
	{
		if (TopologyId == Guid.Empty)
		{
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437974u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_TopologyValidationFailed, TopologyId.ToString(), manager.SearchApplication.Name + " " + manager.SearchApplication.Id.ToString(), "A topology must be stored to be validated.");
			throw new InvalidTopologyException("A topology must be stored to be validated");
		}
		List<Component> list = Components;
		if (previousTopology != null)
		{
			list = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.GetDiff(this, manager.ActiveTopology).ToList();
		}
		foreach (Component item in list)
		{
			item.Validate();
		}
		IEnumerable<Guid> enumerable = list.Select((Component x) => x.ServerId).Distinct();
		foreach (Guid item2 in enumerable)
		{
			SPServer sPServer = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetSPServer(item2);
			if (sPServer == null)
			{
				Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437975u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_TopologyValidationFailed, TopologyId.ToString(), manager.SearchApplication.Name + " " + manager.SearchApplication.Id.ToString(), "Could not find a valid Server in the farm matching server Id : " + item2);
				throw new InvalidTopologyException("Could not find a valid Server in the farm matching server Id : " + item2);
			}
		}
		foreach (Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler item3 in manager.CreateTopologyHandlers())
		{
			item3.Validate(previousTopology, this);
		}
	}

	public void RecoverAdminComponent(AdminComponent adminComponent, string serverName)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2127642u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Starting recovery of {0} to {1}", adminComponent.Name, serverName);
		adminComponent.ServerName = serverName;
		SharePointConfigurationPersistenceLayer sharePointConfigurationPersistenceLayer = new SharePointConfigurationPersistenceLayer(manager.SearchApplication.ApplicationName);
		long highestVersionNumber = sharePointConfigurationPersistenceLayer.GetHighestVersionNumber("AdminComponent", "Constellation");
		SystemClient systemClient = ((highestVersionNumber != 0) ? manager.Admin.BootstrapAdminService(adminComponent, writeBootstrapConfig: false) : manager.Admin.BootstrapAdminService(adminComponent, writeBootstrapConfig: true));
		ISystemManagerManagementAgent managementAgentClient = systemClient.GetManagementAgentClient<ISystemManagerManagementAgent>(adminComponent.Name, "SystemManager");
		managementAgentClient.SetConstellationVersion(highestVersionNumber);
		managementAgentClient.ApplyConstellationVersion(highestVersionNumber);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2127643u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Updating recovered {0}'s server name to database - {1}", adminComponent.Name, serverName);
		manager.Storage.StoreComponent(adminComponent);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2127644u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Finished recovery of {0} to {1}", adminComponent.Name, serverName);
	}

	private void RollbackToCleanSystem(ISearchTopology activatingTopology)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446045u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology Rollback - Resetting System Manager Locations");
		manager.SearchApplication.ResetSystemManagerLocations();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446046u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology Rollback - Cleaning up constellation data");
		SharePointConfigurationPersistenceLayer sharePointConfigurationPersistenceLayer = new SharePointConfigurationPersistenceLayer(manager.SearchApplication.ApplicationName);
		sharePointConfigurationPersistenceLayer.CleanTables();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446047u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology Rollback - Removing all Crawl Components");
		IEnumerable<CrawlComponent> enumerable = activatingTopology.GetComponents().OfType<CrawlComponent>();
		Microsoft.Office.Server.Search.Administration.Topology.CrawlTopologyHandler crawlTopologyHandler = new Microsoft.Office.Server.Search.Administration.Topology.CrawlTopologyHandler(manager);
		foreach (CrawlComponent item in enumerable)
		{
			crawlTopologyHandler.RemoveComponent(item);
		}
	}

	private void RemoveComponentsFromPreviousTopology(ISearchTopology previousTopology, ISearchTopology activatingTopology)
	{
		if (previousTopology != null)
		{
			IEnumerable<Component> diff = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.GetDiff(previousTopology, activatingTopology);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446048u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology - Removing components from previous topology");
			RemoveComponentsFromSystem(diff);
		}
	}

	private void RollbackAddedComponents(ISearchTopology previousTopology, ISearchTopology activatingTopology)
	{
		IEnumerable<Component> diff = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.GetDiff(activatingTopology, previousTopology);
		if (diff.Count() <= 0)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446049u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology - No components to rollback");
			return;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446050u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology - Rollback Components [ Count : {0} ] - [ {1} ]", diff.Count(), string.Join(",", diff));
		RemoveComponentsFromSystem(diff);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446051u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology - Rollback of added components completed");
	}

	private void RemoveComponentsFromSystem(IEnumerable<Component> componentsToRemove)
	{
		IEnumerable<Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler> enumerable = manager.CreateTopologyHandlers();
		if (componentsToRemove == null || componentsToRemove.Count() <= 0)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446080u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "No components to remove.");
			return;
		}
		List<Component> list = new List<Component>();
		foreach (Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler item in enumerable)
		{
			Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler handler2 = item;
			foreach (Component item2 in componentsToRemove.Where((Component x) => x.GetType() == handler2.ComponentType))
			{
				if (handler2.RemoveComponent(item2))
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(919620u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Removing component: {0}", item2);
					list.Add(item2);
				}
			}
		}
		if (list.Count <= 0)
		{
			return;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(919621u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Removed {0} components. Activating updates.", list.Count);
		foreach (Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler item3 in enumerable)
		{
			Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler handler3 = item3;
			item3.ReadyComponents(list.Where((Component x) => x.GetType() == handler3.ComponentType));
		}
	}

	private void TopologyRollbackMarker(ISearchTopology previousTopology, SearchTopologyActivationMarkers marker)
	{
		if (previousTopology != null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446081u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology RollbackInfo Marker set to : [ {0} ]", marker);
			activationInfo.SetActivationMarker(marker);
		}
	}

	private void SaveTopologyActivationInfo(ISearchTopology previousTopology)
	{
		if (previousTopology != null)
		{
			activationInfo.SetTopologyRollBackInfo(previousTopology.TopologyId, TopologyId);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446082u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Saved Topology RollbackInfo - State {0} - ActivatingTopology [ {1} ] - PreviousTopology [ {2} ]", activationInfo.ActivationFailurePoint, activationInfo.ActivatingTopology, activationInfo.PreviousTopology);
		}
	}

	private void RollbackAnalyticsRedistributeData(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology activatingTopology)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2446083u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Topology - Rollback of Analytics Processing Component RedistributeData");
		Microsoft.Office.Server.Search.Administration.Topology.AnalyticsProcessingTopologyHandler analyticsProcessingTopologyHandler = new Microsoft.Office.Server.Search.Administration.Topology.AnalyticsProcessingTopologyHandler(manager);
		analyticsProcessingTopologyHandler.RedistributeData(activatingTopology, previousTopology);
	}

	private void ValidateSku()
	{
		ThrowIfSpfSkuTryToModifyTopology();
		ThrowIfMossStandaloneSkuTryToModifyTopology();
	}

	private void ThrowIfSpfSkuTryToModifyTopology()
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU())
		{
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437976u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_TopologyModificationNotAllowed, TopologyId.ToString(), manager.SearchApplication.Name + " " + manager.SearchApplication.Id.ToString(), "Access to this functionality requires a SharePoint Server Client Access License.");
			throw new InvalidTopologyOperationException("Access to this functionality requires a SharePoint Server Client Access License.");
		}
	}

	private void ThrowIfSearchServiceApplicationIsPaused()
	{
		int num = manager.SearchApplication.IsPaused();
		if (num != 0 && 512 != num)
		{
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437977u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_TopologyModificationNotAllowed, TopologyId.ToString(), manager.SearchApplication.Name + " " + manager.SearchApplication.Id.ToString(), "Topology modification is not possible. SearchServiceApplication is paused.");
			throw new InvalidTopologyOperationException(string.Format(CultureInfo.InvariantCulture, "Topology modification is not possible. SearchServiceApplication '{0}' is paused for with reason(s) other than Index Repartitioning.", new object[1] { manager.SearchApplication.Name }));
		}
	}

	private void ThrowIfTopologyInNotModifiableState()
	{
		if (State != SearchTopologyState.Inactive)
		{
			throw new InvalidTopologyException(string.Concat("Cannot make changes to topology in : ", State, " state"));
		}
	}

	private void ThrowIfMossStandaloneSkuTryToModifyTopology()
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsMOSSSKUStandalone())
		{
			Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437978u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_TopologyModificationNotAllowed, TopologyId.ToString(), manager.SearchApplication.Id.ToString() + " " + manager.SearchApplication.Name, "The Operation is not allowed when you have a Standalone Installation.");
			throw new InvalidTopologyException("The Operation is not allowed when you have a Standalone Installation.");
		}
	}

	internal string GenerateNextComponentName(Type componentType)
	{
		IEnumerable<Component> source = Components.Where((Component c) => c.Name.StartsWith(componentType.Name));
		int num = ((source.Count() != 0) ? source.Max((Component c) => Convert.ToInt32(c.Name.Substring(componentType.Name.Length))) : 0);
		return componentType.Name + (num + 1);
	}

	public override string ToString()
	{
		return string.Format("TopologyId: {0}, CreationDate: {1}, State: {2}, Components: {3}, QueryGraph: {4}", TopologyId, CreationDate, State, string.Join(", ", Components), QueryGraph);
	}

	internal static ITopologyConfiguration GetSettings(Microsoft.Office.Server.Search.Administration.ISearchServiceApplicationAccessor ssa)
	{
		return new Microsoft.Office.Server.Search.Administration.Topology.FlightingTopologyConfiguration(ssa.QueryGraph, ssa.SearchSettings);
	}
}

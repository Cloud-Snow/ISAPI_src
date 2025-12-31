using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("00BB31B5-B41C-4609-AD1D-ACF1694ED523")]
internal class SearchConfigurationJobDefinition : SPAdministrationServiceJobDefinition
{
	[Persisted]
	private string failureMessage = string.Empty;

	[Persisted]
	private Guid searchAppGuid = Guid.Empty;

	[Persisted]
	private bool isCreatingNewSSA;

	[Persisted]
	private Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId currentStageId;

	[Persisted]
	private Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus jobStatus;

	private Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard abstractSearchConfigWizard;

	private Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard originalSearchConfigWizard;

	internal static SearchService LocalSearchService
	{
		get
		{
			SearchService local = SearchService.Local;
			if (local == null)
			{
				ULS.SendTraceTag(1684698166u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigurationJobDefinition.GetRunningJobStatus failed: SearchService.Local is null.");
				throw new ArgumentNullException("SearchService.Local");
			}
			return local;
		}
	}

	internal string FailureMessage => failureMessage;

	internal Guid SearchAppGuid => searchAppGuid;

	internal SearchServiceApplication SearchApplication
	{
		get
		{
			if (SearchAppGuid == Guid.Empty)
			{
				return null;
			}
			return LocalSearchService.SearchApplications.GetValue<SearchServiceApplication>(SearchAppGuid);
		}
	}

	internal bool IsCreatingNewSSA => isCreatingNewSSA;

	internal Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId CurrentStageId => currentStageId;

	internal Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard CurrentSearchConfigWizard
	{
		get
		{
			if (abstractSearchConfigWizard == null)
			{
				Interlocked.CompareExchange(ref abstractSearchConfigWizard, GetAbstractSearchConfigWizard(), null);
			}
			return abstractSearchConfigWizard;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus JobStatus => jobStatus;

	internal Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard OriginalSearchConfigWizard
	{
		get
		{
			if (originalSearchConfigWizard == null)
			{
				if (IsCreatingNewSSA)
				{
					originalSearchConfigWizard = CurrentSearchConfigWizard.GetFarmSearchConfigWizard();
				}
				else
				{
					originalSearchConfigWizard = CurrentSearchConfigWizard;
				}
			}
			return originalSearchConfigWizard;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard FarmSearchConfigWizard => CurrentSearchConfigWizard.GetFarmSearchConfigWizard();

	public SearchConfigurationJobDefinition()
	{
	}

	protected SearchConfigurationJobDefinition(Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard wizard, SPServer server)
		: base(GetJobName(wizard), SearchService.Local, server, SPJobLockType.None)
	{
		searchAppGuid = wizard.SearchAppGuid;
		isCreatingNewSSA = searchAppGuid == Guid.Empty;
		abstractSearchConfigWizard = wizard;
		base.Title = GetJobTitle(wizard);
	}

	public override void Execute(Guid targetInstanceId)
	{
		if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsPostSetupConfigurationRunning())
		{
			ExecuteTimerJob();
		}
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition GetJob(Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard wizardOM)
	{
		return GetJob<Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition>(wizardOM);
	}

	internal static SPRunningJobStatus? GetRunningJobStatus(Guid jobDefinitionId)
	{
		SearchService localSearchService = LocalSearchService;
		foreach (SPRunningJob runningJob in localSearchService.RunningJobs)
		{
			if (object.Equals(runningJob.JobDefinitionId, jobDefinitionId))
			{
				return runningJob.Status;
			}
		}
		return null;
	}

	internal static T GetJob<T>(Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard wizardOM) where T : Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition
	{
		CheckParameter(wizardOM);
		SearchService localSearchService = LocalSearchService;
		return localSearchService.JobDefinitions.GetValue<T>(GetJobName(wizardOM));
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition Create(Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard wizardOM)
	{
		CheckParameter(wizardOM);
		SearchServiceInstance searchServiceInstance = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SelectSearchServiceInstance();
		if (searchServiceInstance == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoSearchServiceInstances));
		}
		ULS.SendTraceTag(9188549u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigurationJobDefinition. Using SearchServiceInstance on server {0} and application name {1}", searchServiceInstance.Server.Name, wizardOM.SearchAppName);
		if (searchServiceInstance.Status != SPObjectStatus.Online)
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.EnsureServiceInstanceOnline(searchServiceInstance);
		}
		Microsoft.Office.Server.Search.Administration.CreateSearchConfigurationTimerJobDelegate<Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition> createSearchConfigTimerJobDelegate = (Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard abstractWizardOM) => new Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition(abstractWizardOM, searchServiceInstance.Server);
		return Create(wizardOM, createSearchConfigTimerJobDelegate);
	}

	internal static T Create<T>(Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard wizardOM, Microsoft.Office.Server.Search.Administration.CreateSearchConfigurationTimerJobDelegate<T> createSearchConfigTimerJobDelegate) where T : Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition
	{
		CheckParameter(wizardOM);
		T job = GetJob<T>(wizardOM);
		if (job != null)
		{
			CheckIfJobReadyToRun(job);
			ULS.SendTraceTag(1684698167u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigurationJobDefinition.Create deletes old job.");
			job.Delete();
		}
		job = createSearchConfigTimerJobDelegate(wizardOM);
		job.StartNow();
		return job;
	}

	internal virtual Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard GetAbstractSearchConfigWizard()
	{
		return new Microsoft.Office.Server.Search.Administration.SearchConfigWizard(SearchAppGuid);
	}

	internal void StartNow()
	{
		CheckIfJobReadyToRun(this);
		jobStatus = Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus.Running;
		failureMessage = string.Empty;
		RunNow();
	}

	protected void ExecuteTimerJob()
	{
		try
		{
			List<Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId> searchConfigurationActionList = CurrentSearchConfigWizard.GetSearchConfigurationActionList();
			int num = 100 / searchConfigurationActionList.Count;
			int num2 = 0;
			foreach (Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId item in searchConfigurationActionList)
			{
				Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId searchConfigWizardFinishStageId = (currentStageId = item);
				EnterStage(searchConfigWizardFinishStageId);
				switch (searchConfigWizardFinishStageId)
				{
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.SearchService:
					FarmSearchConfigWizard.UpdateSearchService();
					break;
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.SearchServiceApplication:
				{
					SearchServiceApplication searchServiceApplication = CurrentSearchConfigWizard.ProvisionSearchServiceApplication();
					if (searchServiceApplication == null)
					{
						ULS.SendTraceTag(1684698168u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "ProvisionSearchServiceApplication returns a null SSA.");
						throw new ArgumentNullException("ssa");
					}
					ULS.SendTraceTag(1684698169u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "ssa.Id ={0} and searchAppGuid = {1}.", searchServiceApplication.Id.ToString(), searchAppGuid.ToString());
					if (searchAppGuid != searchServiceApplication.Id)
					{
						ULS.SendTraceTag(1684698416u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchAppGuid changed from {0} to {1}.", searchAppGuid.ToString(), searchServiceApplication.Id.ToString());
						searchAppGuid = searchServiceApplication.Id;
						ULS.SendTraceTag(1684698417u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Reset abstractSearchConfigWizard to refesh new SearchAppGuid");
						abstractSearchConfigWizard = null;
					}
					Update();
					break;
				}
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.UpdateProperty:
					CurrentSearchConfigWizard.UpdateProperties();
					break;
				default:
					ULS.SendTraceTag(1684698418u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigurationJobDefinition.ExecuteTimerJob failed: unexpected action.");
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigurationTimerJob_UnexpectedAction), new object[1] { searchConfigWizardFinishStageId }));
				}
				RecordProvisionTimeOfStage();
				num2 += num;
				UpdateProgress(num2);
			}
			jobStatus = Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus.Pass;
			ULS.SendTraceTag(1684698419u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigurationJobDefinition.ExecuteTimerJob passed.");
			Cleanup();
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1684698420u, ULSCat.msoulscat_SEARCH_Admin, ex, "SearchConfigurationJobDefinition.ExecuteTimerJob failed with exception at stage: {0}.", CurrentStageId.ToString());
			failureMessage = ex.ToString();
			jobStatus = Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus.Fail;
			RecordProvisionTimeOfStage();
			try
			{
				Cleanup();
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1684698421u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigurationTimerJob Ignoring exception. {0}", ex2.ToString());
			}
			throw;
		}
		finally
		{
			UpdateProgress(100);
			Update();
			Microsoft.Office.Server.Search.Administration.SearchConfigWizard scw = new Microsoft.Office.Server.Search.Administration.SearchConfigWizard(OriginalSearchConfigWizard.SearchAppGuid);
			scw.UpdateIgnoreSPUpdatedConcurrencyException("Record the job exist status and failure message if applicable.", delegate
			{
				if (IsCreatingNewSSA)
				{
					scw.NewCreatedSearchAppGuid = searchAppGuid;
				}
				scw.TimerJobExitStatus = jobStatus;
				scw.TimerJobFailureMessage = failureMessage;
			});
			scw.ClearTopologySettings();
		}
	}

	internal static void ResetWelcomePage()
	{
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		if (!(local != null))
		{
			return;
		}
		using SPSite sPSite = local.Sites["/"];
		if (sPSite == null)
		{
			return;
		}
		SPWeb rootWeb = sPSite.RootWeb;
		if (rootWeb == null)
		{
			throw new ArgumentNullException("web");
		}
		bool allowUnsafeUpdates = rootWeb.AllowUnsafeUpdates;
		try
		{
			if (!rootWeb.AllowUnsafeUpdates)
			{
				rootWeb.AllowUnsafeUpdates = true;
			}
			Microsoft.Office.Server.Search.Administration.SearchServerWizardFeatureReceiver.RemoveWelcomePage(rootWeb);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1684698423u, ULSCat.msoulscat_SEARCH_Admin, ex, "Error removing search configuration wizard as welcome page.");
		}
		finally
		{
			if (rootWeb.AllowUnsafeUpdates != allowUnsafeUpdates)
			{
				rootWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
		}
	}

	private static void Cleanup()
	{
		ResetWelcomePage();
	}

	private static void CheckIfJobReadyToRun(Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition searchConfigurationJobDefinition)
	{
		if (searchConfigurationJobDefinition.JobStatus == Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus.Running)
		{
			string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigurationTimerJob_CreateNewJobFailure_JobExisted), new object[1] { searchConfigurationJobDefinition.Name });
			InvalidOperationException ex = new InvalidOperationException(message);
			ULS.SendExceptionTag(1684698425u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw ex;
		}
	}

	private static string GetJobName(Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard abstractSearchConfigWizard)
	{
		CheckParameter(abstractSearchConfigWizard);
		string text = ((!(abstractSearchConfigWizard.SearchAppGuid == Guid.Empty)) ? string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.SearchConfigurationTimerJob_TimerJobTitleForExistingSSA), new object[1] { abstractSearchConfigWizard.SearchAppName }) : string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.SearchConfigurationTimerJob_TimerJobTitleForNewSSA), new object[1] { abstractSearchConfigWizard.SearchAppName }));
		ULS.SendTraceTag(1684698672u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchConfigurationJobDefinition.GetJobName: {0}.", text);
		return text;
	}

	private static string GetJobTitle(Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard abstractSearchConfigWizard)
	{
		CheckParameter(abstractSearchConfigWizard);
		string text = ((!(abstractSearchConfigWizard.SearchAppGuid == Guid.Empty)) ? string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigurationTimerJob_TimerJobTitleForExistingSSA), new object[1] { abstractSearchConfigWizard.SearchAppName }) : string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigurationTimerJob_TimerJobTitleForNewSSA), new object[1] { abstractSearchConfigWizard.SearchAppName }));
		ULS.SendTraceTag(1684698673u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchConfigurationJobDefinition.GetJobTitle: {0}.", text);
		return text;
	}

	private static void CheckParameter(Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard abstractSearchConfigWizard)
	{
		if (abstractSearchConfigWizard == null)
		{
			ULS.SendTraceTag(1684698674u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigurationJobDefinition.CheckParameter failed: abstractSearchConfigWizard is null.");
			throw new ArgumentNullException("abstractSearchConfigWizard");
		}
	}

	private void EnterStage(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stage)
	{
		OriginalSearchConfigWizard.SetProvisionStartingTime(stage, DateTime.Now);
		currentStageId = stage;
		Update();
	}

	private void RecordProvisionTimeOfStage()
	{
		OriginalSearchConfigWizard.SetProvisionTime(CurrentStageId, DateTime.Now - OriginalSearchConfigWizard.GetProvisionStartingTime(CurrentStageId));
	}
}

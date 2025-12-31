using System.Collections.Generic;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles;

internal class PostProcessingStep : Microsoft.Office.Server.UserProfiles.UserProfileImportJob.SyncJobStep
{
	private SynchronizationStage stage;

	public override SynchronizationStage Stage => stage;

	public PostProcessingStep(Microsoft.Office.Server.UserProfiles.UserProfileImportJob parentJob, bool disabled, SynchronizationStage stage)
		: base(parentJob, disabled)
	{
		this.stage = stage;
	}

	protected override void InitResources(IDictionary<string, int> resources)
	{
		resources.Add("MOSS", 1);
	}

	protected override SynchronizationState Execute()
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.UserProfileApplication;
		while (userProfileApplication.StartPostImportProcessing != 0)
		{
			userProfileApplication.StartPostImportProcessing = 0;
			try
			{
				userProfileApplication.Update();
			}
			catch (SPUpdatedConcurrencyException)
			{
				userProfileApplication = (Microsoft.Office.Server.Administration.UserProfileApplication)userProfileApplication.Clone();
				continue;
			}
			break;
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationJob job = userProfileApplication.GetJob<Microsoft.Office.Server.Administration.ILMProfileSynchronizationJob>();
		if (job != null)
		{
			while (Microsoft.Office.Server.UserProfiles.UserProfileImportJob.IsTimerJobRunning(job))
			{
				Thread.Sleep(30000);
			}
		}
		base.UserProfileApplication.SynchronizationPostProcessing(fCompleteRun: true);
		return SynchronizationState.Idle;
	}
}

using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Health;

namespace Microsoft.Office.Word.Server.Service.Health;

public class TimerJobNotRunning : SPHealthAnalysisRule
{
	public override SPHealthCategory Category => SPHealthCategory.Availability;

	public override SPHealthCheckErrorLevel ErrorLevel => SPHealthCheckErrorLevel.Error;

	public override string Explanation => ResourceHelper.GetString(LocStringId.TimerJobNotRunningHealthRuleExplanation);

	public override string Remedy => ResourceHelper.GetString(LocStringId.TimerJobNotRunningHealthRuleRemedy);

	public override string Summary => ResourceHelper.GetString(LocStringId.TimerJobNotRunningHealthRuleSummary);

	public override long KnowledgeBaseArticleId => 163555L;

	public override SPHealthAnalysisRuleAutomaticExecutionParameters AutomaticExecutionParameters
	{
		get
		{
			SPHealthAnalysisRuleAutomaticExecutionParameters sPHealthAnalysisRuleAutomaticExecutionParameters = new SPHealthAnalysisRuleAutomaticExecutionParameters();
			sPHealthAnalysisRuleAutomaticExecutionParameters.Schedule = SPHealthCheckSchedule.Hourly;
			sPHealthAnalysisRuleAutomaticExecutionParameters.Scope = SPHealthCheckScope.Any;
			sPHealthAnalysisRuleAutomaticExecutionParameters.ServiceType = typeof(WordService);
			return sPHealthAnalysisRuleAutomaticExecutionParameters;
		}
	}

	public override SPHealthCheckStatus Check()
	{
		WordService wordService = WordService.FindService(SPFarm.Local, throwIfNotFound: true);
		foreach (WordServiceApplication item in wordService.Applications.OfType<WordServiceApplication>())
		{
			if (!CheckServiceApp(item))
			{
				return SPHealthCheckStatus.Failed;
			}
		}
		return SPHealthCheckStatus.Passed;
	}

	private bool CheckServiceApp(WordServiceApplication serviceApp)
	{
		if (serviceApp.Database == null)
		{
			return true;
		}
		if (!serviceApp.Database.HasActiveJobs())
		{
			return true;
		}
		if (serviceApp.QueueJob.CheckStatus())
		{
			return true;
		}
		ULSEvent.eventWordServicesTimerJobInactive.Send(serviceApp.QueueJob.Id.ToString(), serviceApp.Name);
		return false;
	}
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Health;

namespace Microsoft.Office.Server.Administration;

[Guid("2A978D91-0347-4b41-A774-98DD0220A4F3")]
internal class StateServiceExpiredSessionHealthRule : SPHealthAnalysisRule
{
	public override long KnowledgeBaseArticleId => 162097L;

	public override string Summary => StringResourceManager.GetString("StateServiceDeleteSessionsJobSummary");

	public override string Explanation => StringResourceManager.GetString("StateServiceDeleteSessionsJobExplanation");

	public override string Remedy => string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("StateServiceDeleteSessionsJobRemedy"), new object[1] { (SPAdministrationWebApplication.Local != null) ? SPAdministrationWebApplication.Local.GetResponseUri(SPUrlZone.Default).AbsoluteUri : "/" });

	public override SPHealthCheckErrorLevel ErrorLevel => SPHealthCheckErrorLevel.Warning;

	public override SPHealthCategory Category => SPHealthCategory.Configuration;

	public override SPHealthAnalysisRuleAutomaticExecutionParameters AutomaticExecutionParameters
	{
		get
		{
			SPHealthAnalysisRuleAutomaticExecutionParameters sPHealthAnalysisRuleAutomaticExecutionParameters = new SPHealthAnalysisRuleAutomaticExecutionParameters();
			sPHealthAnalysisRuleAutomaticExecutionParameters.Schedule = SPHealthCheckSchedule.Daily;
			sPHealthAnalysisRuleAutomaticExecutionParameters.ServiceType = typeof(SPTimerService);
			sPHealthAnalysisRuleAutomaticExecutionParameters.Scope = SPHealthCheckScope.Any;
			return sPHealthAnalysisRuleAutomaticExecutionParameters;
		}
	}

	public override SPHealthCheckStatus Check()
	{
		try
		{
			SPFarm local = SPFarm.Local;
			if (local == null)
			{
				ULS.SendTraceTag(1651862329u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateServiceExpiredSessionHealthRule.Check - Invalid farm");
				return SPHealthCheckStatus.Passed;
			}
			bool flag = false;
			using (IEnumerator<StateDatabase> enumerator = new SPPersistedTypeCollection<StateDatabase>(local).GetEnumerator())
			{
				if (enumerator.MoveNext())
				{
					_ = enumerator.Current;
					flag = true;
				}
			}
			if (!flag)
			{
				ULS.SendTraceTag(1651862576u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateServiceExpiredSessionHealthRule.Check - No StateDatabases found.");
				return SPHealthCheckStatus.Passed;
			}
			foreach (SPJobDefinition jobDefinition in local.TimerService.JobDefinitions)
			{
				if (jobDefinition is StateServiceExpiredSessionJobDefinition && !jobDefinition.IsDisabled)
				{
					ULS.SendTraceTag(1651862577u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateServiceExpiredSessionHealthRule.Check Passed");
					return SPHealthCheckStatus.Passed;
				}
			}
		}
		catch (Exception)
		{
			throw;
		}
		ULS.SendTraceTag(1651862579u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateServiceExpiredSessionHealthRule.Check Failed");
		return SPHealthCheckStatus.Failed;
	}
}

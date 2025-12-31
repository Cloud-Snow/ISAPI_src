using System;
using System.Linq;
using Microsoft.Office.ConversionServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Health;

namespace Microsoft.Office.Word.Server.Service.Health;

public class SettingsOutOfRange : SPHealthAnalysisRule
{
	public override SPHealthCategory Category => SPHealthCategory.Availability;

	public override SPHealthCheckErrorLevel ErrorLevel => SPHealthCheckErrorLevel.Warning;

	public override string Explanation => ResourceHelper.GetString(LocStringId.HealthRuleSettingsOutOfRangeExplanation);

	public override string Remedy => ResourceHelper.GetString(LocStringId.HealthRuleSettingsOutOfRangeRemedy);

	public override string Summary => ResourceHelper.GetString(LocStringId.HealthRuleSettingsOutOfRangeSummary);

	public override long KnowledgeBaseArticleId => 178315L;

	public override SPHealthAnalysisRuleAutomaticExecutionParameters AutomaticExecutionParameters
	{
		get
		{
			SPHealthAnalysisRuleAutomaticExecutionParameters sPHealthAnalysisRuleAutomaticExecutionParameters = new SPHealthAnalysisRuleAutomaticExecutionParameters();
			sPHealthAnalysisRuleAutomaticExecutionParameters.Schedule = SPHealthCheckSchedule.Daily;
			sPHealthAnalysisRuleAutomaticExecutionParameters.Scope = SPHealthCheckScope.All;
			sPHealthAnalysisRuleAutomaticExecutionParameters.ServiceType = typeof(WordService);
			return sPHealthAnalysisRuleAutomaticExecutionParameters;
		}
	}

	public override SPHealthCheckStatus Check()
	{
		if (SPServer.LocalServerRole != SPServerRole.Application && SPServer.LocalServerRole != SPServerRole.SingleServerFarm && SPServer.LocalServerRole != SPServerRole.SingleServer)
		{
			return SPHealthCheckStatus.Passed;
		}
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
		Log.TraceTag(1832024434u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Total Active Processes = {1:N}", serviceApp, serviceApp.TotalActiveProcesses);
		Log.TraceTag(1832024435u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Conversions Per Instance = {1:N}", serviceApp, serviceApp.ConversionsPerInstance);
		Log.TraceTag(1832024436u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Timer Job Frequency = {1:N} minutes", serviceApp, serviceApp.TimerJobFrequency.Hours * 60 + serviceApp.TimerJobFrequency.Minutes);
		int num = serviceApp.TotalActiveProcesses * serviceApp.ConversionsPerInstance / (serviceApp.TimerJobFrequency.Hours * 60 + serviceApp.TimerJobFrequency.Minutes);
		Log.TraceTag(1832024437u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: Actual Ratio = {1:N}; Golden Ratio = {2:N}", serviceApp, num, serviceApp.GoldenRatio);
		if (num > serviceApp.GoldenRatio)
		{
			return false;
		}
		int processorCount = Environment.ProcessorCount;
		Log.TraceTag(1832024438u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: {1}: Processor Count = {2:N}; Total Active Processes = {3:N}", serviceApp, SPServer.Local, processorCount, serviceApp.TotalActiveProcesses);
		if (serviceApp.TotalActiveProcesses > processorCount)
		{
			return false;
		}
		return true;
	}
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.AnalysisEngine.Shared.Services;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.SearchAnalytics.Analytics.DataExtractor;
using Microsoft.Ceres.SearchAnalytics.Analytics.FeedbackAnalysis;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("30F3E837-0F66-49FE-803F-88A92D3A8554")]
public sealed class FeedbackAnalysisJob : AnalyticsJobBase
{
	public const string AnalysisName = "FeedbackAnalysis";

	private const string EnabledKey = "FeedbackAnalysisEnabled";

	private const string ExperimentsKey = "Experiments";

	private const string RunLoggingKey = "RunLogging";

	private const string LastLoggingRunTimeKey = "LastLoggingRunTime";

	private const string AnalysisRuntimeOverrideConfigKey = "AnalysisRuntimeOverride";

	private const string LastLogFeaturesTimeOverrideKey = "LastLogFeaturesTimeOverride";

	[Persisted]
	private string localUlsLogSourceName;

	[Persisted]
	private DateTime runTimeWithOverrideParams;

	[Persisted]
	private string experimentIdWithOverrideParams;

	private readonly TimeSpan timeBetweenLoggingRuns = TimeSpan.FromDays(1.0);

	private readonly TimeSpan timeBetweenFARuns = TimeSpan.FromHours(1.0);

	private DateTime currentRunTime = DateTime.UtcNow;

	internal string LocalUlsLogSourceName
	{
		get
		{
			return localUlsLogSourceName;
		}
		set
		{
			SetValue(ref localUlsLogSourceName, value);
		}
	}

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.FeedbackAnalysis.FeedbackAnalysis, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	public FeedbackAnalysisJob()
	{
		SetAnalysisSchedule();
	}

	public FeedbackAnalysisJob(Guid searchServiceApplicationId, SPPersistedObject parent)
		: base(searchServiceApplicationId, "FeedbackAnalysis", parent)
	{
		SetAnalysisSchedule();
	}

	private void SetAnalysisSchedule()
	{
		TimeSpan starttime = TimeSpan.FromHours(1.0);
		SetSchedule(timeBetweenFARuns, starttime, persist: false);
		FailureModel.RetriesBeforeClearCache = 3;
	}

	internal override void DoStartAnalysis()
	{
		try
		{
			Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("FeedbackAnalysis");
			if (analysisConfiguration.ContainsKey("FeedbackAnalysisEnabled"))
			{
				if (bool.TryParse(analysisConfiguration["FeedbackAnalysisEnabled"], out var result) && result)
				{
					currentRunTime = (analysisConfiguration.ContainsKey("AnalysisRuntimeOverride") ? DateTime.Parse(analysisConfiguration["AnalysisRuntimeOverride"], CultureInfo.InvariantCulture) : DateTime.UtcNow);
					DateTime dateTime = (analysisConfiguration.ContainsKey("LastLoggingRunTime") ? DateTime.Parse(analysisConfiguration["LastLoggingRunTime"], CultureInfo.InvariantCulture) : DateTime.MinValue);
					bool flag = currentRunTime - dateTime >= timeBetweenLoggingRuns;
					if (!flag)
					{
						flag = currentRunTime.AddMinutes(timeBetweenFARuns.TotalMinutes / 2.0) - dateTime >= timeBetweenLoggingRuns;
					}
					analysisConfiguration["RunLogging"] = flag.ToString(CultureInfo.InvariantCulture);
					if (flag)
					{
						if (analysisConfiguration.ContainsKey("LogFeatures") && bool.Parse(analysisConfiguration["LogFeatures"]))
						{
							DateTime dateTime2 = DateTime.MinValue;
							if (analysisConfiguration.ContainsKey("LastLogFeaturesTimeOverride"))
							{
								dateTime2 = DateTime.Parse(analysisConfiguration["LastLogFeaturesTimeOverride"], CultureInfo.InvariantCulture);
								ULS.SendTraceTag(6412369u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "{0}: Logging graph features with override last log time: {1}", LocalUlsLogSourceName, dateTime2);
							}
							else if (dateTime > DateTime.MinValue)
							{
								AnalysisInfo analysis = base.AnalysisEngineAgent.GetAnalysis("PopularWithPeople");
								DateTime? lastRunCompletedStartTime = analysis.LastRunCompletedStartTime;
								if (lastRunCompletedStartTime.HasValue)
								{
									dateTime2 = lastRunCompletedStartTime.Value;
								}
								ULS.SendTraceTag(6412370u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "{0}: Logging graph features with last PWP log time: {1}", LocalUlsLogSourceName, dateTime2);
							}
							analysisConfiguration["LastLogFeaturesTime"] = dateTime.ToString(CultureInfo.InvariantCulture);
						}
						analysisConfiguration["LastLoggingRunTime"] = currentRunTime.ToString(CultureInfo.InvariantCulture);
					}
					string text = (analysisConfiguration["DataExtractorLoggingLevel"] = DataExtractor.GetDataExtractorLoggingLevelFromAnalysisConfig(base.AnalysisEngineAgent.GetAnalysisConfiguration("PopularWithPeople")));
					ULS.SendTraceTag(5817792u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "{0}: DataExtractor logging level is {1}", LocalUlsLogSourceName, text);
					string queuedExperiments = FAHasOverrideParametersToPassOn(analysisConfiguration);
					UpdateThatAnalysisConfigWithExperiments(queuedExperiments, "PeopleRelations");
					UpdateThatAnalysisConfigWithExperiments(queuedExperiments, "PopularWithPeople");
					UpdateThatAnalysisConfigWithExperiments(queuedExperiments, "GraphIndexFeeder");
				}
				base.AnalysisEngineAgent.SetAnalysisConfiguration("FeedbackAnalysis", analysisConfiguration);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5817793u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "Error setting config parameters in FeedbackAnalysis. Exception: {0}", ex.Message);
		}
		base.DoStartAnalysis();
	}

	private string FAHasOverrideParametersToPassOn(Dictionary<string, string> faConfig)
	{
		string text = (faConfig.ContainsKey("Experiments") ? faConfig["Experiments"] : string.Empty);
		if (string.IsNullOrEmpty(text))
		{
			return text;
		}
		ExperimentCollection experimentCollection = ExperimentCollection.FromString(text);
		bool flag = false;
		Experiment experiment = experimentCollection.GetCurrentExperiment();
		bool flag2 = false;
		if (experiment != null)
		{
			if (experiment.State == Experiment.ExperimentState.Started && experiment.TimeLiveStart == FeedbackAnalysisConstants.ALongTimeFromNow)
			{
				DateTime? mostLikelyTimeOfStartOfCurrent = GetMostLikelyTimeOfStartOfCurrent(experimentCollection);
				if (mostLikelyTimeOfStartOfCurrent.HasValue && mostLikelyTimeOfStartOfCurrent.Value < currentRunTime)
				{
					experimentCollection.MarkExperimentStartedAt(experiment.ExperimentId, mostLikelyTimeOfStartOfCurrent.Value);
					ULS.SendTraceTag(5817794u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "FeedbackAnalysis timer-job started ExperimentId = " + experiment.ExperimentId + " at " + mostLikelyTimeOfStartOfCurrent.Value);
					flag = true;
				}
				else
				{
					ULS.SendTraceTag(6148950u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "FeedbackAnalysis timer-job ExperimentId = " + experiment.ExperimentId + " doesnt yet have a TimeLiveStart, waiting for PR/PwP/GIF to complete a run using the override parameters");
				}
			}
			if (experiment.State == Experiment.ExperimentState.Started && experiment.TimeLiveStart != FeedbackAnalysisConstants.ALongTimeFromNow && experiment.TimeLiveStart.Add(experiment.TargetEndTime - experiment.TargetStartTime) <= currentRunTime)
			{
				experimentCollection.MarkCurrentExperimentCompletedAt(currentRunTime);
				flag = true;
				ResetParameterFlags(experiment.ExperimentId);
				flag2 = true;
			}
		}
		if (experiment == null || flag2)
		{
			Experiment nextAvailableExperiment = experimentCollection.GetNextAvailableExperiment();
			if (nextAvailableExperiment != null)
			{
				nextAvailableExperiment.State = Experiment.ExperimentState.Started;
				experimentCollection.CurrentExperimentId = nextAvailableExperiment.ExperimentId;
				experiment = experimentCollection.GetCurrentExperiment();
				FlagParameterDistribution(experiment.ExperimentId);
				flag = true;
			}
			else
			{
				experiment = null;
			}
		}
		string text2 = experimentCollection.ToString();
		if (flag)
		{
			faConfig["Experiments"] = text2;
		}
		if (experiment == null)
		{
			return string.Empty;
		}
		return text2;
	}

	private DateTime? GetMostLikelyTimeOfStartOfCurrent(ExperimentCollection experiments)
	{
		DateTime? time = null;
		if (experiments.CurrentExperimentId == experimentIdWithOverrideParams)
		{
			List<Model> modelDefinitionsFor = experiments.GetModelDefinitionsFor(experiments.CurrentExperimentId);
			CompletedRunOfAnalysisWithParamsFromFA("PeopleRelations", modelDefinitionsFor, ref time);
			CompletedRunOfAnalysisWithParamsFromFA("PopularWithPeople", modelDefinitionsFor, ref time);
			CompletedRunOfAnalysisWithParamsFromFA("GraphIndexFeeder", modelDefinitionsFor, ref time);
		}
		return time;
	}

	private void UpdateThatAnalysisConfigWithExperiments(string queuedExperiments, string dependentAnalysisName)
	{
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration(dependentAnalysisName);
		analysisConfiguration["Experiments"] = queuedExperiments;
		base.AnalysisEngineAgent.SetAnalysisConfiguration(dependentAnalysisName, analysisConfiguration);
	}

	private void CompletedRunOfAnalysisWithParamsFromFA(string analysisName, List<Model> modelsInExperiment, ref DateTime? time)
	{
		bool flag = false;
		foreach (Model item in modelsInExperiment)
		{
			if (item.AnalysisNameToOverrideFeatureWeights.ContainsKey(analysisName))
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			return;
		}
		try
		{
			AnalysisInfo analysis = base.AnalysisEngineAgent.GetAnalysis(analysisName);
			DateTime dateTime = analysis.LastRunCompletedStartTime ?? DateTime.MaxValue;
			DateTime value = analysis.LastRunCompletedTime ?? DateTime.MinValue;
			if (dateTime.CompareTo(runTimeWithOverrideParams) > 0 && (!time.HasValue || (time.HasValue && value.CompareTo(time) > 0)))
			{
				time = value;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5817797u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, LocalUlsLogSourceName + " : Error obtaining runtimes of {0} for book-keeping. Exception: {1}", analysisName, ex.Message);
		}
	}

	private void FlagParameterDistribution(string experimentId)
	{
		runTimeWithOverrideParams = currentRunTime;
		experimentIdWithOverrideParams = experimentId;
		ULS.SendTraceTag(5817796u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, LocalUlsLogSourceName + " : PopularWithPeople, PeopleRelations and GIF timer jobs will be run with override parameters for ExperimentId = " + experimentId);
	}

	private void ResetParameterFlags(string experimentId)
	{
		runTimeWithOverrideParams = DateTime.MinValue;
		experimentIdWithOverrideParams = string.Empty;
		ULS.SendTraceTag(5817795u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, LocalUlsLogSourceName + " : ExperimentId = " + experimentId + " completed at " + currentRunTime);
	}

	protected override void ExecuteInternal(IAnalysisEngineAgent analysisEngine)
	{
		LocalUlsLogSourceName = string.Format(CultureInfo.InvariantCulture, "{0}Timerjob-{1}", new object[2] { base.Name, base.SsaId });
		base.ExecuteInternal(analysisEngine);
	}

	internal override void OnAnalysisCompleted()
	{
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("FeedbackAnalysis");
		StringBuilder stringBuilder = new StringBuilder();
		if (analysisConfiguration.ContainsKey("FeedbackAnalysisEnabled") && bool.TryParse(analysisConfiguration["FeedbackAnalysisEnabled"], out var result) && result)
		{
			stringBuilder.AppendFormat("FeedbackAnalysisEnabled={0}\t", bool.TrueString);
		}
		else
		{
			stringBuilder.AppendFormat("FeedbackAnalysisEnabled={0}\t", bool.FalseString);
		}
		if (analysisConfiguration.ContainsKey("AnalysisRuntimeOverride"))
		{
			stringBuilder.AppendFormat("AnalysisRuntime={0}\t", analysisConfiguration["AnalysisRuntimeOverride"]);
		}
		else
		{
			stringBuilder.AppendFormat("AnalysisRuntime={0}\t", DateTime.UtcNow);
		}
		if (analysisConfiguration.ContainsKey("LastLoggingRunTime"))
		{
			stringBuilder.AppendFormat("LastLoggingRunTimeKey={0}\t", analysisConfiguration["LastLoggingRunTime"]);
		}
		if (analysisConfiguration.ContainsKey("RunLogging"))
		{
			stringBuilder.AppendFormat("RunLoggingKey={0}\t", analysisConfiguration["RunLogging"]);
		}
		string arg = (analysisConfiguration.ContainsKey("Experiments") ? analysisConfiguration["Experiments"] : string.Empty);
		stringBuilder.AppendFormat("Experiments={0}", arg);
		stringBuilder.AppendFormat("runTimeWithOverrideParams={0}\t", runTimeWithOverrideParams.ToString(CultureInfo.InvariantCulture));
		stringBuilder.AppendFormat("experimentIdWithOverrideParams={0}\t", experimentIdWithOverrideParams);
		ULS.SendTraceTag(6317589u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "{0}: Analysis completed with the following parameters = {1}", LocalUlsLogSourceName, stringBuilder.ToString());
		base.OnAnalysisCompleted();
	}
}

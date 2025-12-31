using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class ExperimentTenantMetrics : SPSimpleUsageEvent
{
	internal Guid ExperimentId;

	internal Guid ModelId;

	internal bool IsTreatment;

	internal string TenantId;

	internal string MetricType;

	internal double Value;

	public ExperimentTenantMetrics(Guid pExperimentId, Guid pModelId, bool pIsTreatment, string pTenantId, string pMetricType, double pValue)
	{
		ExperimentId = pExperimentId;
		ModelId = pModelId;
		IsTreatment = pIsTreatment;
		TenantId = pTenantId;
		MetricType = pMetricType;
		Value = pValue;
	}

	internal ExperimentTenantMetrics()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("ExperimentId", ExperimentId);
		dictionary.Add("ModelId", ModelId);
		dictionary.Add("IsTreatment", IsTreatment);
		dictionary.Add("TenantId", TenantId);
		dictionary.Add("MetricType", MetricType);
		dictionary.Add("Value", Value);
		SPSimpleUsageEventLog.WriteLog("ExperimentTenantMetrics", dictionary);
	}

	public static void WriteLog(Guid pExperimentId, Guid pModelId, bool pIsTreatment, string pTenantId, string pMetricType, double pValue)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("ExperimentId", pExperimentId);
		dictionary.Add("ModelId", pModelId);
		dictionary.Add("IsTreatment", pIsTreatment);
		dictionary.Add("TenantId", pTenantId);
		dictionary.Add("MetricType", pMetricType);
		dictionary.Add("Value", pValue);
		SPSimpleUsageEventLog.WriteLog("ExperimentTenantMetrics", dictionary);
	}
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPExecutionLog : ExecutionLog
{
	private static HashSet<string> monitoredEvents = new HashSet<string>
	{
		"BindingTask3", "BindingTask13", "BindingTask14", "BindingTask16", "BindingTask17", "ComplianceService5", "ComplianceService6", "ComplianceService8", "PolicyConfigChangeEventHandler0", "PolicyConfigChangeEventHandler14",
		"DarTask2", "DarTask4", "DarTask5", "DarTask7", "TaskGenerator2", "TaskGenerator7"
	};

	public override void LogOneEntry(string client, string correlationId, EventType eventType, string contextData, Exception exception)
	{
		string text = ((exception != null) ? ("Exception: " + exception.ToString()) : string.Empty);
		ULS.SendTraceTag(4206817u, ULSCat.msoulscat_DLC_Policy, ConvertUlsTraceLevel(eventType), "{0}:{1} {2}", (client == null) ? "SharePoint" : client, contextData, text);
	}

	public override void LogInformation(string client, string tenantId, string correlationId, string contextData, params KeyValuePair<string, object>[] customData)
	{
		ULS.SendTraceTag(6094937u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, GetLogString(client, tenantId, correlationId, contextData, null, customData));
	}

	public override void LogVerbose(string client, string tenantId, string correlationId, string contextData, params KeyValuePair<string, object>[] customData)
	{
		ULS.SendTraceTag(6094938u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, GetLogString(client, tenantId, correlationId, contextData, null, customData));
	}

	public override void LogWarnining(string client, string tenantId, string correlationId, string contextData, params KeyValuePair<string, object>[] customData)
	{
		ULS.SendTraceTag(6094939u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, GetLogString(client, tenantId, correlationId, contextData, null, customData));
	}

	public override void LogError(string client, string tenantId, string correlationId, Exception exception, string contextData, params KeyValuePair<string, object>[] customData)
	{
		ULS.SendTraceTag(6094940u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, GetLogString(client, tenantId, correlationId, contextData, exception, customData));
		if (customData != null && customData.Any((KeyValuePair<string, object> pair) => pair.Key == "Tag" && IsMonitored(pair.Value.ToString())))
		{
			ULSEvent.eventDlcCompliancePlaformProcessingError_sssss.Send(string.IsNullOrEmpty(tenantId) ? Guid.Empty.ToString() : tenantId, string.IsNullOrEmpty(correlationId) ? string.Empty : correlationId, string.IsNullOrEmpty(contextData) ? string.Empty : contextData, GetCustomDataString(customData), (exception != null) ? exception.ToString() : string.Empty);
		}
	}

	public override void LogOneEntry(string client, string tenantId, string correlationId, EventType eventType, string tag, string contextData, Exception exception, params KeyValuePair<string, object>[] customData)
	{
		ULS.SendTraceTag(4801300u, ULSCat.msoulscat_DLC_Policy, ConvertUlsTraceLevel(eventType), GetLogString((client == null) ? "SharePoint" : client, tenantId, correlationId, contextData, exception, customData));
	}

	public override void LogOneEntry(uint tagId, string client, string tenantId, string correlationId, EventType eventType, string tag, string contextData, Exception exception, params KeyValuePair<string, object>[] customData)
	{
		ULS.SendTraceTag(tagId, ULSCat.msoulscat_DLC_Policy, ConvertUlsTraceLevel(eventType), GetLogString((client == null) ? "SharePoint" : client, tenantId, correlationId, contextData, exception, customData));
	}

	private static string GetLogString(string client, string tenantId, string correlationId, string contextData, Exception exception, params KeyValuePair<string, object>[] customData)
	{
		string text = ((exception != null) ? ("Exception: " + exception.ToString()) : string.Empty);
		return string.Format(CultureInfo.InvariantCulture, "{0}:{1}; MsoTenantId: {2}; CorrelationId: {3}; CorCustom Data: {4} {5}", (client == null) ? "SharePoint" : client, contextData, tenantId, correlationId, GetCustomDataString(customData), text);
	}

	private static string GetCustomDataString(params KeyValuePair<string, object>[] customData)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (customData != null)
		{
			for (int i = 0; i < customData.Length; i++)
			{
				KeyValuePair<string, object> keyValuePair = customData[i];
				stringBuilder.AppendFormat("{0}={1}", keyValuePair.Key, keyValuePair.Value);
			}
		}
		return stringBuilder.ToString();
	}

	private static ULSTraceLevel ConvertUlsTraceLevel(EventType eventType)
	{
		return eventType switch
		{
			EventType.CriticalError => ULSTraceLevel.Unexpected, 
			EventType.Error => ULSTraceLevel.Unexpected, 
			EventType.Warning => ULSTraceLevel.High, 
			EventType.Information => ULSTraceLevel.Medium, 
			EventType.Verbose => ULSTraceLevel.Verbose, 
			_ => ULSTraceLevel.Medium, 
		};
	}

	private static bool IsMonitored(string name)
	{
		return monitoredEvents.Contains(name);
	}
}

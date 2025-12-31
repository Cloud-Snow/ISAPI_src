using System;
using System.Globalization;
using System.Workflow.Runtime;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Workflow;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

internal static class Utils
{
	internal static string LogError(WorkflowContext context, bool logToHistoryList, SR.Ids id, params object[] data)
	{
		CultureInfo cultureInfo = ((context != null) ? new CultureInfo((int)context.Web.Language, useUserOverride: false) : CultureInfo.CurrentUICulture);
		string text = SR.GetString(id, cultureInfo);
		if (data != null && data.Length > 0)
		{
			object[] array = new object[data.Length];
			for (int i = 0; i < data.Length; i++)
			{
				if (data[i] is SR.Ids)
				{
					array[i] = SR.GetString((SR.Ids)data[i], cultureInfo);
				}
				else
				{
					array[i] = data[i];
				}
			}
			text = string.Format(cultureInfo, text, array);
		}
		ULS.SendTraceTag(896218219u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, text);
		if (context != null && logToHistoryList)
		{
			SPWorkflow.CreateHistoryEvent(context.Web, WorkflowEnvironment.WorkflowInstanceId, 10, context.InitiatorUser, TimeSpan.MinValue, string.Empty, text, string.Empty);
		}
		return text;
	}
}

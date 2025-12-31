using System;
using System.Collections;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Workflow;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(TaskExistsDescendantValidator))]
[ToolboxItem(typeof(ActivityToolboxItem))]
public class SendTaskEmail : EmailActivity
{
	public static DependencyProperty __ActivationPropertiesProperty = DependencyProperty.Register("__ActivationProperties", typeof(SPWorkflowActivationProperties), typeof(SendTaskEmail));

	[SRDescription(SR.Ids.ActivationPropertiesDescription)]
	public SPWorkflowActivationProperties __ActivationProperties
	{
		get
		{
			return (SPWorkflowActivationProperties)GetValue(__ActivationPropertiesProperty);
		}
		set
		{
			SetValue(__ActivationPropertiesProperty, value);
		}
	}

	protected override void AddAdditionalHeaders(StringDictionary headers)
	{
		if (base.__Context == null)
		{
			return;
		}
		if (headers == null)
		{
			throw new ArgumentNullException("headers");
		}
		Hashtable hashtable = null;
		for (Activity activity = this; activity != null; activity = activity.Parent)
		{
			if (activity is OnTaskPending onTaskPending)
			{
				hashtable = onTaskPending.TaskHashtable;
				break;
			}
			if (activity is OnTaskExpired onTaskExpired)
			{
				hashtable = onTaskExpired.TaskHashtable;
				break;
			}
			if (activity is OnTaskCompleted onTaskCompleted)
			{
				hashtable = onTaskCompleted.TaskHashtable;
				break;
			}
		}
		if (hashtable != null)
		{
			headers["Content-Class"] = "MSWorkflowTask";
			headers["X-Sharing-Title"] = hashtable[SPBuiltInFieldId.Title].ToString();
			headers["X-Sharing-ItemID"] = hashtable[SPBuiltInFieldId.ID].ToString();
			if (DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.WorkflowEncodeXSharingWSSBaseUrlHeader))
			{
				headers["X-Sharing-WSSBaseUrl"] = SPEncode.UrlEncodeAsUrl(__ActivationProperties.WebUrl, encodeUnicodeCharacters: true);
			}
			else
			{
				headers["X-Sharing-WSSBaseUrl"] = __ActivationProperties.WebUrl;
			}
			headers["X-Sharing-Remote-Uid"] = base.__Context.TaskListGuid.ToUpper(CultureInfo.InvariantCulture);
		}
	}
}

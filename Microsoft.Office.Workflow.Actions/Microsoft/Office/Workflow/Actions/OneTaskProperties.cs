using System;
using System.Collections;
using Microsoft.Office.Workflow.Utility;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.Workflow.Actions;

[Serializable]
internal class OneTaskProperties
{
	internal Guid _taskId;

	internal SPWorkflowTaskProperties _creationProperties;

	internal string _executor = string.Empty;

	internal string _outcome;

	internal string _reason;

	internal SPWorkflowTaskProperties _afterProperties;

	internal bool _gotDeleted;

	internal bool _gotChanged;

	internal bool _doneWaiting;

	internal Guid _taskChangedSubscriptionId;

	internal Guid _taskDeletedSubscriptionId;

	internal Guid _taskTimeoutSubscriptionId = Guid.Empty;

	internal DateTime _taskTimeout;

	internal Hashtable _unwantedProperties;

	internal int _taskItemId;

	private Guid _executionId = Guid.Empty;

	private OneTaskProperties _createOnComplete;

	private Contact _contact;

	private int _stageNum;

	private bool _completionIncrementsCompletionCount = true;

	private bool _creationIncrementsAssignmentCount = true;

	internal OneTaskProperties CreateOnComplete
	{
		get
		{
			return _createOnComplete;
		}
		set
		{
			if (value != null)
			{
				CompletionIncrementsCompletionCount = false;
			}
			_createOnComplete = value;
		}
	}

	internal bool IsTaskStarted => TaskItemId != 0;

	internal Guid ExecutionId
	{
		get
		{
			return _executionId;
		}
		set
		{
			_executionId = value;
		}
	}

	internal int TaskItemId
	{
		get
		{
			return _taskItemId;
		}
		set
		{
			_taskItemId = value;
		}
	}

	internal int StageNum
	{
		get
		{
			return _stageNum;
		}
		set
		{
			_stageNum = value;
		}
	}

	internal bool CreationIncrementsAssignmentCount
	{
		get
		{
			return _creationIncrementsAssignmentCount;
		}
		set
		{
			_creationIncrementsAssignmentCount = value;
		}
	}

	internal bool CompletionIncrementsCompletionCount
	{
		get
		{
			return _completionIncrementsCompletionCount;
		}
		set
		{
			_completionIncrementsCompletionCount = value;
		}
	}

	internal Contact AssignedToContact
	{
		get
		{
			return _contact;
		}
		set
		{
			_contact = value;
		}
	}

	internal OneTaskProperties()
	{
		_taskId = Guid.NewGuid();
		_reason = string.Empty;
		_creationProperties = new SPWorkflowTaskProperties();
		_afterProperties = new SPWorkflowTaskProperties();
		_unwantedProperties = new Hashtable();
		_unwantedProperties["WorkflowVersion"] = true;
		_unwantedProperties[SPBuiltInFieldId.WorkflowVersion] = true;
		_unwantedProperties["ID"] = true;
		_unwantedProperties[SPBuiltInFieldId.ID] = true;
		_unwantedProperties["GUID"] = true;
		_unwantedProperties[SPBuiltInFieldId.GUID] = true;
	}
}

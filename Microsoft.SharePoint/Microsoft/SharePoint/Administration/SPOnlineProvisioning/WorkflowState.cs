using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Xml.Serialization;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

[Serializable]
public class WorkflowState
{
	private List<TaskType> m_CompletedTasks = new List<TaskType>();

	private List<TaskType> m_FailedTasks = new List<TaskType>();

	private WorkflowStatus m_Status;

	public int RetryCount { get; set; }

	public int FailoverCount { get; set; }

	public List<TaskType> CompletedTasks => m_CompletedTasks;

	public List<TaskType> FailedTasks => m_FailedTasks;

	public WorkflowStatus Status
	{
		get
		{
			return m_Status;
		}
		set
		{
			m_Status = value;
		}
	}

	public string WorkItemData { get; set; }

	public string LastError { get; set; }

	public string MachineName { get; set; }

	public DateTime LastTaskFinished { get; set; }

	public string AcceptingMachineName { get; set; }

	public DateTime LastExecutionStartTime { get; set; }

	public string RescheduleReason { get; set; }

	public static string Serialize(WorkflowState state)
	{
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(WorkflowState));
		using StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		xmlSerializer.Serialize(stringWriter, state);
		return stringWriter.ToString();
	}

	public static WorkflowState Deserialize(string workflowXml)
	{
		if (!string.IsNullOrEmpty(workflowXml))
		{
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(WorkflowState));
			using StringReader textReader = new StringReader(workflowXml);
			return xmlSerializer.Deserialize(textReader) as WorkflowState;
		}
		return new WorkflowState();
	}
}

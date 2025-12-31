using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Contains methods that encapsulate Project Server workflow activities and methods, for use with version 4 of Windows Workflow Foundation (WF4).</summary>
[ScriptType("PS.WorkflowActivities", ServerTypeId = "{7601f2aa-a0f0-43d5-b109-5e228abc0809}")]
public class WorkflowActivities : ClientObject
{
	/// <summary>Creates an instance of the WorkflowActivities class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowActivities(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Creates a project from a SharePoint list item, where the project uses the specified enterprise project type (EPT).</summary>
	/// <returns>The GUID of the newly created project.</returns>
	/// <param name="webId">The GUID of the SharePoint site (SPWeb) that contains the list.</param>
	/// <param name="listId">The GUID of the list (SPList) that contains the project item.</param>
	/// <param name="itemId">The GUID of the project item (SPListItem) within the list.</param>
	/// <param name="eptId">The GUID of the EPT.</param>
	[Remote]
	public ClientResult<Guid> CreateProjectFromListItem(Guid webId, Guid listId, int itemId, Guid eptId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "CreateProjectFromListItem", new object[4] { webId, listId, itemId, eptId });
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	/// <summary>Updates the Status column in the SharePoint project idea list with a status string.</summary>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="status">The status message to write to the idea status column.</param>
	[Remote]
	public void UpdateIdeaListItemStatus(Guid projectId, string status)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateIdeaListItemStatus", new object[2] { projectId, status });
		context.AddQuery(query);
	}

	/// <summary>Reads the value of of the specified project property by using the SharePoint SPFieldType.Currency type.</summary>
	/// <returns>The Currency value of the property.</returns>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	[Remote]
	public ClientResult<double> ReadCurrencyProperty(Guid projectId, string propertyId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ReadCurrencyProperty", new object[2] { projectId, propertyId });
		context.AddQuery(clientAction);
		ClientResult<double> clientResult = new ClientResult<double>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	/// <summary>Reads the value of of the specified project property by using the SharePoint SPFieldType.DateTime type.</summary>
	/// <returns>The DateTime value of the property.</returns>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	[Remote]
	public ClientResult<DateTime> ReadDateTimeProperty(Guid projectId, string propertyId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ReadDateTimeProperty", new object[2] { projectId, propertyId });
		context.AddQuery(clientAction);
		ClientResult<DateTime> clientResult = new ClientResult<DateTime>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	/// <summary>Reads the value of of the specified project property by using the SharePoint SPFieldType.Integer type.</summary>
	/// <returns>The Integer value of the property.</returns>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	[Remote]
	public ClientResult<int> ReadIntegerProperty(Guid projectId, string propertyId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ReadIntegerProperty", new object[2] { projectId, propertyId });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	/// <summary>Reads the value of the specified project property by using the SharePoint SPFieldType.Boolean type.</summary>
	/// <returns>The Boolean value of the property.</returns>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	[Remote]
	public ClientResult<bool> ReadBooleanProperty(Guid projectId, string propertyId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ReadBooleanProperty", new object[2] { projectId, propertyId });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	/// <summary>Reads the value of of the specified project property by using the SharePoint SPFieldType.Number type.</summary>
	/// <returns>The Number value of the property.</returns>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	[Remote]
	public ClientResult<double> ReadNumberProperty(Guid projectId, string propertyId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ReadNumberProperty", new object[2] { projectId, propertyId });
		context.AddQuery(clientAction);
		ClientResult<double> clientResult = new ClientResult<double>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	/// <summary>Reads the value of of the specified project property by using the SharePoint SPFieldType.Text type.</summary>
	/// <returns>The Text value of the property.</returns>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	[Remote]
	public ClientResult<string> ReadTextProperty(Guid projectId, string propertyId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ReadTextProperty", new object[2] { projectId, propertyId });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	/// <summary>Reads the value of of the specified project property by using the SharePoint SPFieldType.Guid type.</summary>
	/// <returns>The Guid value of the property.</returns>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	[Remote]
	public ClientResult<Guid> ReadGuidProperty(Guid projectId, string propertyId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ReadGuidProperty", new object[2] { projectId, propertyId });
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	/// <summary>Reads the String value of of the specified project property.</summary>
	/// <returns>The String value of the property.</returns>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	[Remote]
	public ClientResult<string> ReadProjectProperty(Guid projectId, string propertyId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ReadProjectProperty", new object[2] { projectId, propertyId });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	/// <summary>Updates the value of of the specified project property by using the SharePoint SPFieldType.Currency type.</summary>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	/// <param name="value_">The Currency value to update.</param>
	[Remote]
	public void UpdateCurrencyProperty(Guid projectId, string propertyId, double value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateCurrencyProperty", new object[3] { projectId, propertyId, value });
		context.AddQuery(query);
	}

	/// <summary>Updates the value of of the specified project property by using the SharePoint SPFieldType.DateTime type.</summary>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	/// <param name="value_">The DateTime value to update.</param>
	[Remote]
	public void UpdateDateTimeProperty(Guid projectId, string propertyId, DateTime value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateDateTimeProperty", new object[3] { projectId, propertyId, value });
		context.AddQuery(query);
	}

	/// <summary>Updates the value of of the specified project property by using the SharePoint SPFieldType.Integer type.</summary>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	/// <param name="value_">The Integer value to update.</param>
	[Remote]
	public void UpdateIntegerProperty(Guid projectId, string propertyId, int value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateIntegerProperty", new object[3] { projectId, propertyId, value });
		context.AddQuery(query);
	}

	/// <summary>Updates the value of the specified project property by using the SharePoint SPFieldType.Boolean type.</summary>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	/// <param name="value_">The Boolean value to update.</param>
	[Remote]
	public void UpdateBooleanProperty(Guid projectId, string propertyId, bool value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateBooleanProperty", new object[3] { projectId, propertyId, value });
		context.AddQuery(query);
	}

	/// <summary>Updates the value of of the specified project property by using the SharePoint SPFieldType.Number type.</summary>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	/// <param name="value_">The Number value to update.</param>
	[Remote]
	public void UpdateNumberProperty(Guid projectId, string propertyId, double value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateNumberProperty", new object[3] { projectId, propertyId, value });
		context.AddQuery(query);
	}

	/// <summary>Updates the value of of the specified project property by using the SharePoint SPFieldType.Text type.</summary>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	/// <param name="value_">The Text value to update.</param>
	[Remote]
	public void UpdateTextProperty(Guid projectId, string propertyId, string value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateTextProperty", new object[3] { projectId, propertyId, value });
		context.AddQuery(query);
	}

	/// <summary>Updates the value of of the specified project property by using the SharePoint SPFieldType.Guid type.</summary>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="propertyId">The GUID of the property to read.</param>
	/// <param name="value_">The Guid value to update.</param>
	[Remote]
	public void UpdateGuidProperty(Guid projectId, string propertyId, Guid value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateGuidProperty", new object[3] { projectId, propertyId, value });
		context.AddQuery(query);
	}

	/// <summary>Updates the status value and the status information for a Project Server workflow stage.</summary>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="stageId">The GUID of the workflow stage.</param>
	/// <param name="statusInformation">The status information value to update.</param>
	/// <param name="stageStatusValue">The stage status value to set; can be one of the constants in the <see cref="T:Microsoft.ProjectServer.Client.UpdateProjectStageStatusFieldValue" /> enumeration.</param>
	/// <param name="append">True if the information text is appended; false if the information text is replaced.</param>
	[Remote]
	public void UpdateProjectStageStatus(Guid projectId, Guid stageId, string statusInformation, UpdateProjectStageStatusFieldValue stageStatusValue, bool append)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateProjectStageStatus", new object[5] { projectId, stageId, statusInformation, stageStatusValue, append });
		context.AddQuery(query);
	}

	/// <summary>Attempts to enter the specified workflow stage for the project.</summary>
	/// <param name="projectId">The GUID of the project.</param>
	/// <param name="stageId">The GUID of the workflow stage.</param>
	[Remote]
	public void EnterProjectStage(Guid projectId, Guid stageId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "EnterProjectStage", new object[2] { projectId, stageId });
		context.AddQuery(query);
	}

	/// <summary>Checks whether the current workflow stage requirements are satisfied.</summary>
	/// <returns>A ReadyToLeaveProjectStageValue enumeration constant that indicates which (if any) stage requirements are not satisfied.</returns>
	/// <param name="projectId">The GUID of the project.</param>
	[Remote]
	public ClientResult<ReadyToLeaveProjectStageValue> ReadyToLeaveProjectStage(Guid projectId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ReadyToLeaveProjectStage", new object[1] { projectId });
		context.AddQuery(clientAction);
		ClientResult<ReadyToLeaveProjectStageValue> clientResult = new ClientResult<ReadyToLeaveProjectStageValue>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void LeaveProjectStage(Guid projectId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "LeaveProjectStage", new object[1] { projectId });
		context.AddQuery(query);
	}
}

using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of <see cref="T:Microsoft.ProjectServer.Client.StatusAssignment" /> objects, which are assignments in a status update.</summary>
[ScriptType("PS.StatusAssignmentCollection", ServerTypeId = "{56f309de-fe00-4402-aa65-f4bdf264a1df}")]
public class StatusAssignmentCollection : ClientObjectCollection<StatusAssignment>
{
	/// <summary>Creates an instance of the StatusAssignmentCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public StatusAssignmentCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Reads the timephased data for assignments that are within the specified start date and end date.</summary>
	/// <returns>The timephased data.</returns>
	/// <param name="start">The start date.</param>
	/// <param name="end">The end date.</param>
	[Remote]
	public TimePhase GetTimePhase(DateTime start, DateTime end)
	{
		ClientRuntimeContext context = base.Context;
		return new TimePhase(context, new ObjectPathMethod(context, base.Path, "GetTimePhase", new object[2] { start, end }));
	}

	/// <summary>Returns the assignment that is specified by the <see cref="P:Microsoft.ProjectServer.Client.StatusAssignment.Id" /> value.</summary>
	/// <returns>The assignment in the status update.</returns>
	/// <param name="objectId">The string representation of the GUID for the status assignment.</param>
	[Remote]
	public StatusAssignment GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, StatusAssignment> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, StatusAssignment>)value;
		}
		else
		{
			dictionary = new Dictionary<string, StatusAssignment>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		StatusAssignment value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new StatusAssignment(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public StatusAssignment GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, StatusAssignment> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, StatusAssignment>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, StatusAssignment>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		StatusAssignment value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new StatusAssignment(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	/// <summary>Adds the assignment that is specified by the <see cref="T:Microsoft.ProjectServer.Client.StatusAssignmentCreationInformation" /> object to the collection.</summary>
	/// <returns>The assignment for the status update.</returns>
	/// <param name="parameters">The properties of the status assignment to create.</param>
	[Remote]
	public StatusAssignment Add(StatusAssignmentCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		StatusAssignment statusAssignment = new StatusAssignment(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		statusAssignment.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(statusAssignment.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, statusAssignment);
		context.AddQuery(objectIdentityQuery);
		AddChild(statusAssignment);
		return statusAssignment;
	}

	/// <summary>Removes the specified assignment from the collection.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="assignment">The assignment to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(StatusAssignment assignment)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { assignment });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(assignment);
		return clientResult;
	}

	/// <summary>Updates the status assignment collection and saves changes in the collection to Project Server.</summary>
	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}

	/// <summary>Submit all updates to assignments in the StatusAssignmentCollection for approval.</summary>
	/// <param name="comment">The text comment for the status submission.</param>
	[Remote]
	public void SubmitAllStatusUpdates(string comment)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SubmitAllStatusUpdates", new object[1] { comment });
		context.AddQuery(query);
	}
}

using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of <see cref="T:Microsoft.ProjectServer.Client.DraftAssignment" /> objects.</summary>
[ScriptType("PS.DraftAssignmentCollection", ServerTypeId = "{fc63c328-5967-4990-a5a9-0c3e3c702b99}")]
public class DraftAssignmentCollection : ClientObjectCollection<DraftAssignment>
{
	/// <summary>Creates an instance of the DraftAssignmentCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public DraftAssignmentCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the draft assignment that is specified by the <see cref="P:Microsoft.ProjectServer.Client.Assignment.Id" /> value.</summary>
	/// <returns>The draft assignment.</returns>
	/// <param name="objectId">The string representation of the assignment GUID.</param>
	[Remote]
	public DraftAssignment GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, DraftAssignment> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, DraftAssignment>)value;
		}
		else
		{
			dictionary = new Dictionary<string, DraftAssignment>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		DraftAssignment value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new DraftAssignment(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public DraftAssignment GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, DraftAssignment> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, DraftAssignment>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, DraftAssignment>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		DraftAssignment value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new DraftAssignment(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	/// <summary>Adds the draft assignment that is specified by the <see cref="T:Microsoft.ProjectServer.Client.AssignmentCreationInformation" /> object to the collection.</summary>
	/// <returns>The draft assignment.</returns>
	/// <param name="parameters">The properties of the draft assignment to create.</param>
	[Remote]
	public DraftAssignment Add(AssignmentCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		DraftAssignment draftAssignment = new DraftAssignment(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		draftAssignment.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(draftAssignment.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, draftAssignment);
		context.AddQuery(objectIdentityQuery);
		AddChild(draftAssignment);
		return draftAssignment;
	}

	/// <summary>Removes the specified draft assignment from the collection.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="assignment">The draft assignment to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(DraftAssignment assignment)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { assignment });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(assignment);
		return clientResult;
	}
}

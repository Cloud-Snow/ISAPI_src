using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of workflow <see cref="T:Microsoft.ProjectServer.Client.Phase" /> objects.</summary>
[ScriptType("PS.PhaseCollection", ServerTypeId = "{f5fbfc2b-9866-4903-8f39-b20efc731085}")]
public class PhaseCollection : ClientObjectCollection<Phase>
{
	/// <summary>Creates an instance of the PhaseCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public PhaseCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the workflow phase that is specified by the <see cref="P:Microsoft.ProjectServer.Client.Phase.Id" /> value.</summary>
	/// <returns>The workflow phase.</returns>
	/// <param name="objectId">The string representation of the workflow phase GUID.</param>
	[Remote]
	public Phase GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, Phase> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, Phase>)value;
		}
		else
		{
			dictionary = new Dictionary<string, Phase>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		Phase value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new Phase(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public Phase GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, Phase> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, Phase>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, Phase>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		Phase value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new Phase(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	/// <summary>Updates the workflow phase collection.</summary>
	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}

	/// <summary>Adds the workflow phase that is specified by the <see cref="T:Microsoft.ProjectServer.Client.PhaseCreationInformation" /> object to the collection.</summary>
	/// <returns>The workflow phase.</returns>
	[Remote]
	public Phase Add(PhaseCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		Phase phase = new Phase(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		phase.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(phase.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, phase);
		context.AddQuery(objectIdentityQuery);
		AddChild(phase);
		return phase;
	}

	/// <summary>Removes the specified workflow phase from the collection.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="phase">The workflow phase to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(Phase phase)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { phase });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(phase);
		return clientResult;
	}
}

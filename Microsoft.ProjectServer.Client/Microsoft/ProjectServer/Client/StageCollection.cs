using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of workflow <see cref="T:Microsoft.ProjectServer.Client.Stage" /> objects.</summary>
[ScriptType("PS.StageCollection", ServerTypeId = "{79c2beb5-f9fe-46c5-96b2-13c440eca23b}")]
public class StageCollection : ClientObjectCollection<Stage>
{
	/// <summary>Creates an instance of the StageCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public StageCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the workflow stage that is specified by the <see cref="P:Microsoft.ProjectServer.Client.Stage.Id" /> value.</summary>
	/// <returns>The workflow stage.</returns>
	/// <param name="objectId">The string representation of the workflow stage GUID.</param>
	[Remote]
	public Stage GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, Stage> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, Stage>)value;
		}
		else
		{
			dictionary = new Dictionary<string, Stage>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		Stage value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new Stage(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public Stage GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, Stage> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, Stage>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, Stage>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		Stage value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new Stage(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	/// <summary>Updates the workflow stage collection.</summary>
	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}

	/// <summary>Adds the workflow stage that is specified by the <see cref="T:Microsoft.ProjectServer.Client.StageCreationInformation" /> object to the collection.</summary>
	/// <returns>The workflow stage.</returns>
	[Remote]
	public Stage Add(StageCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		Stage stage = new Stage(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		stage.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(stage.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, stage);
		context.AddQuery(objectIdentityQuery);
		AddChild(stage);
		return stage;
	}

	/// <summary>Removes the specified workflow stage from the collection.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="stage">The workflow stage to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(Stage stage)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { stage });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(stage);
		return clientResult;
	}
}

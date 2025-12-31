using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of <see cref="T:Microsoft.ProjectServer.Client.StageCustomField" /> objects, which are custom fields in a workflow stage.</summary>
[ScriptType("PS.StageCustomFieldCollection", ServerTypeId = "{6c05cbb3-dc3b-49e7-81e6-aa6c79c3f9d1}")]
public class StageCustomFieldCollection : ClientObjectCollection<StageCustomField>
{
	/// <summary>Creates an instance of the StageCustomFieldCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public StageCustomFieldCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the stage custom field that is specified by the <see cref="P:Microsoft.ProjectServer.Client.StageCustomField.Id" /> value.</summary>
	/// <returns>The custom field in the workflow stage.</returns>
	/// <param name="objectId">The string representation of the custom field GUID.</param>
	[Remote]
	public StageCustomField GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, StageCustomField> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, StageCustomField>)value;
		}
		else
		{
			dictionary = new Dictionary<string, StageCustomField>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		StageCustomField value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new StageCustomField(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public StageCustomField GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, StageCustomField> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, StageCustomField>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, StageCustomField>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		StageCustomField value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new StageCustomField(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	/// <summary>Adds the custom field that is specified by the <see cref="T:Microsoft.ProjectServer.Client.StageCustomFieldCreationInformation" /> object to the collection.</summary>
	/// <returns>The custom field for the workflow stage.</returns>
	/// <param name="creationInfo">The properties of the custom field to add to the stage.</param>
	[Remote]
	public StageCustomField Add(StageCustomFieldCreationInformation creationInfo)
	{
		ClientRuntimeContext context = base.Context;
		StageCustomField stageCustomField = new StageCustomField(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { creationInfo }));
		stageCustomField.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(stageCustomField.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, stageCustomField);
		context.AddQuery(objectIdentityQuery);
		AddChild(stageCustomField);
		return stageCustomField;
	}

	/// <summary>Removes the specified stage custom field from the collection.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="field">The custom field to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(StageCustomField field)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { field });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(field);
		return clientResult;
	}
}

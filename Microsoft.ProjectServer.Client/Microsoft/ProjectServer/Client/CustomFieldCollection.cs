using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of <see cref="T:Microsoft.ProjectServer.Client.CustomField" /> objects.</summary>
[ScriptType("PS.CustomFieldCollection", ServerTypeId = "{323e3bc2-228d-4139-9b37-d479fd1bc6c3}")]
public class CustomFieldCollection : ClientObjectCollection<CustomField>
{
	/// <summary>Creates an instance of the CustomFieldCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public CustomFieldCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Adds the custom field that is specified by the <see cref="T:Microsoft.ProjectServer.Client.CustomFieldCreationInformation" /> object to the collection.</summary>
	/// <returns>The custom field.</returns>
	/// <param name="parameters">The properties of the custom field to create.</param>
	[Remote]
	public CustomField Add(CustomFieldCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		CustomField customField = new CustomField(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		customField.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(customField.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, customField);
		context.AddQuery(objectIdentityQuery);
		AddChild(customField);
		return customField;
	}

	/// <summary>Removes the specified custom field from the collection.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="field">The custom field to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(CustomField field)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { field });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(field);
		return clientResult;
	}

	/// <summary>Returns the custom field that is specified by the <see cref="P:Microsoft.ProjectServer.Client.CustomField.Id" /> value.</summary>
	/// <returns>The custom field.</returns>
	/// <param name="objectId">The string representation of the custom field GUID.</param>
	[Remote]
	public CustomField GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, CustomField> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, CustomField>)value;
		}
		else
		{
			dictionary = new Dictionary<string, CustomField>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		CustomField value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new CustomField(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public CustomField GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, CustomField> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, CustomField>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, CustomField>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		CustomField value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new CustomField(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	[Remote]
	public CustomField GetByAppAlternateId(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, CustomField> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByAppAlternateId", out var value))
		{
			dictionary = (Dictionary<string, CustomField>)value;
		}
		else
		{
			dictionary = new Dictionary<string, CustomField>();
			base.ObjectData.MethodReturnObjects["GetByAppAlternateId"] = dictionary;
		}
		CustomField value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new CustomField(context, new ObjectPathMethod(context, base.Path, "GetByAppAlternateId", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	/// <summary>Updates the custom field collection.</summary>
	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}
}

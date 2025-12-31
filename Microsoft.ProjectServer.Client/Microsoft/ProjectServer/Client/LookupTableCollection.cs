using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of <see cref="T:Microsoft.ProjectServer.Client.LookupTable" /> objects.</summary>
[ScriptType("PS.LookupTableCollection", ServerTypeId = "{95cc6d14-55c8-4357-9f21-8cc8f0c33c71}")]
public class LookupTableCollection : ClientObjectCollection<LookupTable>
{
	/// <summary>Creates an instance of the LookupTableCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public LookupTableCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the lookup table that is specified by the <see cref="P:Microsoft.ProjectServer.Client.LookupTable.Id" /> value.</summary>
	/// <returns>The lookup table.</returns>
	/// <param name="objectId">The string representation of the lookup table GUID.</param>
	[Remote]
	public LookupTable GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, LookupTable> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, LookupTable>)value;
		}
		else
		{
			dictionary = new Dictionary<string, LookupTable>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		LookupTable value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new LookupTable(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public LookupTable GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, LookupTable> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, LookupTable>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, LookupTable>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		LookupTable value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new LookupTable(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	[Remote]
	public LookupTable GetByAppAlternateId(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, LookupTable> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByAppAlternateId", out var value))
		{
			dictionary = (Dictionary<string, LookupTable>)value;
		}
		else
		{
			dictionary = new Dictionary<string, LookupTable>();
			base.ObjectData.MethodReturnObjects["GetByAppAlternateId"] = dictionary;
		}
		LookupTable value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new LookupTable(context, new ObjectPathMethod(context, base.Path, "GetByAppAlternateId", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	/// <summary>Adds the lookup table that is specified by the <see cref="T:Microsoft.ProjectServer.Client.LookupTableCreationInformation" /> object to the collection.</summary>
	/// <returns>The lookup table.</returns>
	/// <param name="parameters">The properties of the lookup table to create.</param>
	[Remote]
	public LookupTable Add(LookupTableCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		LookupTable lookupTable = new LookupTable(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		lookupTable.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(lookupTable.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, lookupTable);
		context.AddQuery(objectIdentityQuery);
		AddChild(lookupTable);
		return lookupTable;
	}

	/// <summary>Removes the specified lookup table from the collection.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="table">The lookup table to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(LookupTable table)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { table });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(table);
		return clientResult;
	}

	/// <summary>Updates the lookup table collection.</summary>
	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}
}

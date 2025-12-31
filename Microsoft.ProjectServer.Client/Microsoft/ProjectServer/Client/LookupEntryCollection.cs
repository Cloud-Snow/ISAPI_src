using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of <see cref="T:Microsoft.ProjectServer.Client.LookupTableEntry" /> objects.</summary>
[ScriptType("PS.LookupEntryCollection", ServerTypeId = "{55ea707e-5da5-4a2a-a30a-cbb44541ee69}")]
public class LookupEntryCollection : ClientObjectCollection<LookupEntry>
{
	/// <summary>Creates an instance of the LookupTableEntryCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public LookupEntryCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the lookup table entry that is specified by the <see cref="P:Microsoft.ProjectServer.Client.LookupTableEntry.Id" /> value.</summary>
	/// <returns>The lookup table entry.</returns>
	/// <param name="objectId">The string representation of the lookup table entry GUID.</param>
	[Remote]
	public LookupEntry GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, LookupEntry> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, LookupEntry>)value;
		}
		else
		{
			dictionary = new Dictionary<string, LookupEntry>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		LookupEntry value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new LookupEntry(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public LookupEntry GetByAppAlternateId(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, LookupEntry> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByAppAlternateId", out var value))
		{
			dictionary = (Dictionary<string, LookupEntry>)value;
		}
		else
		{
			dictionary = new Dictionary<string, LookupEntry>();
			base.ObjectData.MethodReturnObjects["GetByAppAlternateId"] = dictionary;
		}
		LookupEntry value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new LookupEntry(context, new ObjectPathMethod(context, base.Path, "GetByAppAlternateId", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public LookupEntry GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, LookupEntry> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, LookupEntry>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, LookupEntry>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		LookupEntry value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new LookupEntry(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	/// <summary>Adds the lookup table entry that is specified by the <see cref="T:Microsoft.ProjectServer.Client.LookupTableEntryCreationInformation" /> object to the collection.</summary>
	/// <returns>The lookup table entry.</returns>
	/// <param name="parameters">The properties of the lookup table entry to create.</param>
	[Remote]
	public LookupEntry Add(LookupEntryCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		LookupEntry lookupEntry = new LookupEntry(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		lookupEntry.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(lookupEntry.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, lookupEntry);
		context.AddQuery(objectIdentityQuery);
		AddChild(lookupEntry);
		return lookupEntry;
	}

	/// <summary>Removes the specified lookup table entry from the collection.</summary>
	/// <returns>True if the object is removed from the collection; otherwise, False.</returns>
	/// <param name="entry">The lookup table entry to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(LookupEntry entry)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { entry });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(entry);
		return clientResult;
	}
}

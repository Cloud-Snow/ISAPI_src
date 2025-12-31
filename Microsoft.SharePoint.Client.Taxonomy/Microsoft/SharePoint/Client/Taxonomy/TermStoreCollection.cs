using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.TermStoreCollection", ServerTypeId = "{e4a57a1e-7778-43ff-a88a-d5a61b231afa}")]
public sealed class TermStoreCollection : ClientObjectCollection<TermStore>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public TermStoreCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public TermStore GetById(Guid index)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, TermStore> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, TermStore>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, TermStore>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		TermStore value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(index, out value2))
		{
			return value2;
		}
		value2 = new TermStore(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { index }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[index] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}

	[Remote]
	public TermStore GetByName(string index)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, TermStore> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByName", out var value))
		{
			dictionary = (Dictionary<string, TermStore>)value;
		}
		else
		{
			dictionary = new Dictionary<string, TermStore>(StringComparer.OrdinalIgnoreCase);
			base.ObjectData.MethodReturnObjects["GetByName"] = dictionary;
		}
		TermStore value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(index, out value2))
		{
			return value2;
		}
		value2 = new TermStore(context, new ObjectPathMethod(context, base.Path, "GetByName", new object[1] { index }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[index] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}
}

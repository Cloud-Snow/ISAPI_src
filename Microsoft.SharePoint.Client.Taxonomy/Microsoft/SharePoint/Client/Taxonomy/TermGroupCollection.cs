using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.TermGroupCollection", ServerTypeId = "{fef2acdd-8fb1-40b9-a8b0-ccd9512a9105}")]
public sealed class TermGroupCollection : ClientObjectCollection<TermGroup>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public TermGroupCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public TermGroup GetById(Guid index)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, TermGroup> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, TermGroup>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, TermGroup>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		TermGroup value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(index, out value2))
		{
			return value2;
		}
		value2 = new TermGroup(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { index }));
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
	public TermGroup GetByName(string index)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, TermGroup> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByName", out var value))
		{
			dictionary = (Dictionary<string, TermGroup>)value;
		}
		else
		{
			dictionary = new Dictionary<string, TermGroup>(StringComparer.OrdinalIgnoreCase);
			base.ObjectData.MethodReturnObjects["GetByName"] = dictionary;
		}
		TermGroup value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(index, out value2))
		{
			return value2;
		}
		value2 = new TermGroup(context, new ObjectPathMethod(context, base.Path, "GetByName", new object[1] { index }));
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

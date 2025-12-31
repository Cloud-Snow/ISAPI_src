using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.TermSetCollection", ServerTypeId = "{659df998-3955-45fa-b64e-3d6ca277a97a}")]
public class TermSetCollection : ClientObjectCollection<TermSet>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public TermSetCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public TermSet GetById(Guid index)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, TermSet> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, TermSet>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, TermSet>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		TermSet value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(index, out value2))
		{
			return value2;
		}
		value2 = new TermSet(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { index }));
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
	public TermSet GetByName(string index)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, TermSet> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByName", out var value))
		{
			dictionary = (Dictionary<string, TermSet>)value;
		}
		else
		{
			dictionary = new Dictionary<string, TermSet>(StringComparer.OrdinalIgnoreCase);
			base.ObjectData.MethodReturnObjects["GetByName"] = dictionary;
		}
		TermSet value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(index, out value2))
		{
			return value2;
		}
		value2 = new TermSet(context, new ObjectPathMethod(context, base.Path, "GetByName", new object[1] { index }));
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

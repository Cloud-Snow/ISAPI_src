using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.TermCollection", ServerTypeId = "{ac6d0da8-9769-4425-a395-6413a9a0367e}")]
public sealed class TermCollection : ClientObjectCollection<Term>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public TermCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public Term GetById(Guid index)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, Term> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, Term>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, Term>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		Term value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(index, out value2))
		{
			return value2;
		}
		value2 = new Term(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { index }));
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
	public Term GetByName(string index)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, Term> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByName", out var value))
		{
			dictionary = (Dictionary<string, Term>)value;
		}
		else
		{
			dictionary = new Dictionary<string, Term>(StringComparer.OrdinalIgnoreCase);
			base.ObjectData.MethodReturnObjects["GetByName"] = dictionary;
		}
		Term value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(index, out value2))
		{
			return value2;
		}
		value2 = new Term(context, new ObjectPathMethod(context, base.Path, "GetByName", new object[1] { index }));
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

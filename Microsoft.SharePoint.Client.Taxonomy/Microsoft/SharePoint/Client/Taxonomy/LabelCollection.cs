using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.LabelCollection", ServerTypeId = "{1849dc80-6aed-4acc-a38f-18caf1d7a216}")]
public sealed class LabelCollection : ClientObjectCollection<Label>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public LabelCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public Label GetByValue(string index)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, Label> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByValue", out var value))
		{
			dictionary = (Dictionary<string, Label>)value;
		}
		else
		{
			dictionary = new Dictionary<string, Label>(StringComparer.OrdinalIgnoreCase);
			base.ObjectData.MethodReturnObjects["GetByValue"] = dictionary;
		}
		Label value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(index, out value2))
		{
			return value2;
		}
		value2 = new Label(context, new ObjectPathMethod(context, base.Path, "GetByValue", new object[1] { index }));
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

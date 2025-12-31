using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.RecycleBinItemCollection", ServerTypeId = "{9bfb60cf-1aca-484c-a845-5f2d4ef20865}")]
public sealed class RecycleBinItemCollection : ClientObjectCollection<RecycleBinItem>
{
	private void EmptyCollectionData()
	{
		List<object> data = base.Data;
		while (data.Count > 0)
		{
			data.RemoveAt(data.Count - 1);
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public RecycleBinItemCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public RecycleBinItem GetById(Guid id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, RecycleBinItem> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, RecycleBinItem>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, RecycleBinItem>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		RecycleBinItem value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new RecycleBinItem(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		return value2;
	}

	[Remote]
	public void DeleteAll()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteAll", null);
		context.AddQuery(query);
		EmptyCollectionData();
	}

	[Remote]
	public void RestoreAll()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "RestoreAll", null);
		context.AddQuery(query);
		EmptyCollectionData();
	}
}

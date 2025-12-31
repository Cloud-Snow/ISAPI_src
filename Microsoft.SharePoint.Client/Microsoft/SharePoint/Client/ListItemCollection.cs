using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ListItemCollection", ServerTypeId = "{1722df25-a4d3-44bb-a1c6-04dbb90e9d91}")]
public class ListItemCollection : ClientObjectCollection<ListItem>
{
	[Remote]
	public ListItemCollectionPosition ListItemCollectionPosition
	{
		get
		{
			CheckUninitializedProperty("ListItemCollectionPosition");
			return (ListItemCollectionPosition)base.ObjectData.Properties["ListItemCollectionPosition"];
		}
	}

	public ListItem GetById(string id)
	{
		return GetByStringId(id);
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ListItemCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		string text;
		if ((text = peekedName) != null && text == "ListItemCollectionPosition")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ListItemCollectionPosition"] = reader.Read<ListItemCollectionPosition>();
		}
		return flag;
	}

	[Remote]
	public ListItem GetById(int id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<int, ListItem> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<int, ListItem>)value;
		}
		else
		{
			dictionary = new Dictionary<int, ListItem>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		ListItem value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new ListItem(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		return value2;
	}

	[Remote]
	internal ListItem GetByStringId(string sId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, ListItem> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByStringId", out var value))
		{
			dictionary = (Dictionary<string, ListItem>)value;
		}
		else
		{
			dictionary = new Dictionary<string, ListItem>();
			base.ObjectData.MethodReturnObjects["GetByStringId"] = dictionary;
		}
		ListItem value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(sId, out value2))
		{
			return value2;
		}
		value2 = new ListItem(context, new ObjectPathMethod(context, base.Path, "GetByStringId", new object[1] { sId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[sId] = value2;
		}
		return value2;
	}
}

using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

public sealed class ClientObjectList<T> : ClientObjectCollection<T> where T : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public ClientObjectList(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override void FromJson(JsonReader reader)
	{
		if (reader == null)
		{
			throw new ArgumentNullException("reader");
		}
		base.Data.Clear();
		if (reader.PeekTokenType() == JsonTokenType.Null)
		{
			SetAsNull();
			reader.ReadObject();
			return;
		}
		if (reader.PeekTokenType() == JsonTokenType.ArrayStart)
		{
			object[] array = reader.ReadObjectArray();
			for (int i = 0; i < array.Length; i++)
			{
				AddChild(array[i] as T);
			}
		}
		else
		{
			reader.ReadObjectStart();
			bool flag = false;
			while (reader.PeekTokenType() != JsonTokenType.ObjectEnd)
			{
				string text = reader.PeekName();
				if (text == "_Child_Items_")
				{
					reader.ReadName();
					object[] array2 = reader.ReadObjectArray();
					if (flag)
					{
						continue;
					}
					for (int j = 0; j < array2.Length; j++)
					{
						if (array2[j] is T obj)
						{
							AddChild(obj);
						}
					}
					flag = true;
				}
				else
				{
					reader.ReadName();
					reader.ReadObject();
				}
			}
			reader.ReadObjectEnd();
		}
		SetDataInited();
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override bool CustomFromJson(JsonReader reader)
	{
		return false;
	}
}

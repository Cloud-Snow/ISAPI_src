using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.OrderInfo", ServerTypeId = "{8c385903-1e43-4256-8037-f7ff442154ec}")]
public sealed class OrderInfo : ClientObject
{
	[Remote]
	public SortableTaskField Field
	{
		get
		{
			CheckUninitializedProperty("Field");
			return (SortableTaskField)base.ObjectData.Properties["Field"];
		}
		set
		{
			base.ObjectData.Properties["Field"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Field", value));
			}
		}
	}

	[Remote]
	public bool IsDescending
	{
		get
		{
			CheckUninitializedProperty("IsDescending");
			return (bool)base.ObjectData.Properties["IsDescending"];
		}
		set
		{
			base.ObjectData.Properties["IsDescending"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsDescending", value));
			}
		}
	}

	public OrderInfo(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{8c385903-1e43-4256-8037-f7ff442154ec}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public OrderInfo(ClientRuntimeContext context, ObjectPath objectPath)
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
		switch (peekedName)
		{
		case "Field":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Field"] = reader.ReadEnum<SortableTaskField>();
			break;
		case "IsDescending":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsDescending"] = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}

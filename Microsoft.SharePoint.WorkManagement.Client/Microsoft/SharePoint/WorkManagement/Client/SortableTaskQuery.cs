using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.SortableTaskQuery", ServerTypeId = "{f43ab2f6-b0e1-46f7-8ff6-a96540f7f595}")]
public sealed class SortableTaskQuery : ClientObject
{
	[Remote]
	public TaskQuery CoreQuery
	{
		get
		{
			TaskQuery taskQuery;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CoreQuery", out var value))
			{
				taskQuery = (TaskQuery)value;
			}
			else
			{
				taskQuery = new TaskQuery(base.Context, new ObjectPathProperty(base.Context, base.Path, "CoreQuery"));
				base.ObjectData.ClientObjectProperties["CoreQuery"] = taskQuery;
			}
			return taskQuery;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["CoreQuery"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CoreQuery", value));
			}
		}
	}

	[Remote]
	public OrderInfo Order
	{
		get
		{
			OrderInfo orderInfo;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Order", out var value))
			{
				orderInfo = (OrderInfo)value;
			}
			else
			{
				orderInfo = new OrderInfo(base.Context, new ObjectPathProperty(base.Context, base.Path, "Order"));
				base.ObjectData.ClientObjectProperties["Order"] = orderInfo;
			}
			return orderInfo;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["Order"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Order", value));
			}
		}
	}

	public SortableTaskQuery(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{f43ab2f6-b0e1-46f7-8ff6-a96540f7f595}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SortableTaskQuery(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CoreQuery":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CoreQuery", CoreQuery, reader);
			CoreQuery.FromJson(reader);
			break;
		case "Order":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Order", Order, reader);
			Order.FromJson(reader);
			break;
		}
		return flag;
	}
}

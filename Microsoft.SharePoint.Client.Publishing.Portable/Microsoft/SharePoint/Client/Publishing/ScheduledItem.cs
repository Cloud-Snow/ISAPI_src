using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.ScheduledItem", ServerTypeId = "{e4353749-4aa8-438c-8a8d-ac8052b60449}")]
public class ScheduledItem : ClientObject
{
	[Remote]
	public DateTime EndDate
	{
		get
		{
			CheckUninitializedProperty("EndDate");
			return (DateTime)base.ObjectData.Properties["EndDate"];
		}
		set
		{
			base.ObjectData.Properties["EndDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EndDate", value));
			}
		}
	}

	[Remote]
	public ListItem ListItem
	{
		get
		{
			ListItem listItem;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ListItem", out var value))
			{
				listItem = (ListItem)value;
			}
			else
			{
				listItem = new ListItem(base.Context, new ObjectPathProperty(base.Context, base.Path, "ListItem"));
				base.ObjectData.ClientObjectProperties["ListItem"] = listItem;
			}
			return listItem;
		}
	}

	[Remote]
	public DateTime StartDate
	{
		get
		{
			CheckUninitializedProperty("StartDate");
			return (DateTime)base.ObjectData.Properties["StartDate"];
		}
		set
		{
			base.ObjectData.Properties["StartDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "StartDate", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ScheduledItem(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "EndDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EndDate"] = reader.ReadDateTime();
			break;
		case "ListItem":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ListItem", ListItem, reader);
			ListItem.FromJson(reader);
			break;
		case "StartDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StartDate"] = reader.ReadDateTime();
			break;
		}
		return flag;
	}

	[Remote]
	public void Schedule(string approvalComment)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Schedule", new object[1] { approvalComment });
		context.AddQuery(query);
	}
}

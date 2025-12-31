using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.Event", ServerTypeId = "{93368f3b-bf66-4eb6-89cb-b0118f42d4b0}")]
public class Event : ClientObject
{
	[Remote]
	public string EventName
	{
		get
		{
			CheckUninitializedProperty("EventName");
			return (string)base.ObjectData.Properties["EventName"];
		}
		set
		{
			base.ObjectData.Properties["EventName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EventName", value));
			}
		}
	}

	[Remote]
	public int Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (int)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public string SourceName
	{
		get
		{
			CheckUninitializedProperty("SourceName");
			return (string)base.ObjectData.Properties["SourceName"];
		}
		set
		{
			base.ObjectData.Properties["SourceName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SourceName", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Event(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "EventName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EventName"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadInt32();
			break;
		case "SourceName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SourceName"] = reader.ReadString();
			break;
		}
		return flag;
	}
}

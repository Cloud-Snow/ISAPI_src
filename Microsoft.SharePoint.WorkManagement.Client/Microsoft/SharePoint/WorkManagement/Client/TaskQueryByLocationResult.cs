using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.TaskQueryByLocationResult", ServerTypeId = "{c71139af-b900-4597-b03f-b46e7605c163}")]
public sealed class TaskQueryByLocationResult : ClientObject
{
	[Remote]
	public TaskQueryErrorType Error
	{
		get
		{
			CheckUninitializedProperty("Error");
			return (TaskQueryErrorType)base.ObjectData.Properties["Error"];
		}
		set
		{
			base.ObjectData.Properties["Error"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Error", value));
			}
		}
	}

	[Remote]
	public string ErrorMessage
	{
		get
		{
			CheckUninitializedProperty("ErrorMessage");
			return (string)base.ObjectData.Properties["ErrorMessage"];
		}
		set
		{
			base.ObjectData.Properties["ErrorMessage"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ErrorMessage", value));
			}
		}
	}

	[Remote]
	public LocationGroupClientCollection Results
	{
		get
		{
			LocationGroupClientCollection locationGroupClientCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Results", out var value))
			{
				locationGroupClientCollection = (LocationGroupClientCollection)value;
			}
			else
			{
				locationGroupClientCollection = new LocationGroupClientCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Results"));
				base.ObjectData.ClientObjectProperties["Results"] = locationGroupClientCollection;
			}
			return locationGroupClientCollection;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["Results"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Results", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TaskQueryByLocationResult(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Error":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Error"] = reader.ReadEnum<TaskQueryErrorType>();
			break;
		case "ErrorMessage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ErrorMessage"] = reader.ReadString();
			break;
		case "Results":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Results", Results, reader);
			Results.FromJson(reader);
			break;
		}
		return flag;
	}
}

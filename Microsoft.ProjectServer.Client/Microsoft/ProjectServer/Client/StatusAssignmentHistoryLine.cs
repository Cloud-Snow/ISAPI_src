using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.StatusAssignmentHistoryLine", ServerTypeId = "{849701b0-c41f-4de9-84e2-2d80978a037a}")]
public class StatusAssignmentHistoryLine : ClientObject
{
	[Remote]
	public User Author
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Author", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "Author"));
				base.ObjectData.ClientObjectProperties["Author"] = user;
			}
			return user;
		}
	}

	[Remote]
	public string Comment
	{
		get
		{
			CheckUninitializedProperty("Comment");
			return (string)base.ObjectData.Properties["Comment"];
		}
	}

	[Remote]
	public StatusApprovalType Decision
	{
		get
		{
			CheckUninitializedProperty("Decision");
			return (StatusApprovalType)base.ObjectData.Properties["Decision"];
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public DateTime Submitted
	{
		get
		{
			CheckUninitializedProperty("Submitted");
			return (DateTime)base.ObjectData.Properties["Submitted"];
		}
	}

	[Remote]
	public StatusUpdateType UpdateType
	{
		get
		{
			CheckUninitializedProperty("UpdateType");
			return (StatusUpdateType)base.ObjectData.Properties["UpdateType"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public StatusAssignmentHistoryLine(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Author":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Author", Author, reader);
			Author.FromJson(reader);
			break;
		case "Comment":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Comment"] = reader.ReadString();
			break;
		case "Decision":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Decision"] = reader.ReadEnum<StatusApprovalType>();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "Submitted":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Submitted"] = reader.ReadDateTime();
			break;
		case "UpdateType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UpdateType"] = reader.ReadEnum<StatusUpdateType>();
			break;
		}
		return flag;
	}
}

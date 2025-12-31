using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.GroupAndUserStatus", ServerTypeId = "{d2fea808-72d6-446e-b028-c860e7df0b62}")]
public class GroupAndUserStatus : ClientObject
{
	[Remote]
	public Group Group
	{
		get
		{
			Group obj;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Group", out var value))
			{
				obj = (Group)value;
			}
			else
			{
				obj = new Group(base.Context, new ObjectPathProperty(base.Context, base.Path, "Group"));
				base.ObjectData.ClientObjectProperties["Group"] = obj;
			}
			return obj;
		}
	}

	[Remote]
	public GroupMembershipStatus Status
	{
		get
		{
			CheckUninitializedProperty("Status");
			return (GroupMembershipStatus)base.ObjectData.Properties["Status"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public GroupAndUserStatus(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Group":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Group", Group, reader);
			Group.FromJson(reader);
			break;
		case "Status":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Status"] = reader.ReadEnum<GroupMembershipStatus>();
			break;
		}
		return flag;
	}
}

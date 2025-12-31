using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.ChangedTermSet", ServerTypeId = "{5e776e93-0414-44a7-9a54-a00c594ed47c}")]
public sealed class ChangedTermSet : ChangedItem
{
	[Remote]
	public Guid FromGroupId
	{
		get
		{
			CheckUninitializedProperty("FromGroupId");
			return (Guid)base.ObjectData.Properties["FromGroupId"];
		}
	}

	[Remote]
	public Guid GroupId
	{
		get
		{
			CheckUninitializedProperty("GroupId");
			return (Guid)base.ObjectData.Properties["GroupId"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ChangedTermSet(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "FromGroupId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FromGroupId"] = reader.ReadGuid();
			break;
		case "GroupId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GroupId"] = reader.ReadGuid();
			break;
		}
		return flag;
	}
}

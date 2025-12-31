using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.RelatedField", ServerTypeId = "{a91deb1a-2f24-4ac5-a1a6-3b1e530c307f}")]
public class RelatedField : ClientObject
{
	[Remote]
	public Guid FieldId
	{
		get
		{
			CheckUninitializedProperty("FieldId");
			return (Guid)base.ObjectData.Properties["FieldId"];
		}
	}

	[Remote]
	public Guid ListId
	{
		get
		{
			CheckUninitializedProperty("ListId");
			return (Guid)base.ObjectData.Properties["ListId"];
		}
	}

	[Remote]
	public List LookupList
	{
		get
		{
			List list;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("LookupList", out var value))
			{
				list = (List)value;
			}
			else
			{
				list = new List(base.Context, new ObjectPathProperty(base.Context, base.Path, "LookupList"));
				base.ObjectData.ClientObjectProperties["LookupList"] = list;
			}
			return list;
		}
	}

	[Remote]
	public RelationshipDeleteBehaviorType RelationshipDeleteBehavior
	{
		get
		{
			CheckUninitializedProperty("RelationshipDeleteBehavior");
			return (RelationshipDeleteBehaviorType)base.ObjectData.Properties["RelationshipDeleteBehavior"];
		}
	}

	[Remote]
	public Guid WebId
	{
		get
		{
			CheckUninitializedProperty("WebId");
			return (Guid)base.ObjectData.Properties["WebId"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public RelatedField(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "FieldId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FieldId"] = reader.ReadGuid();
			break;
		case "ListId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ListId"] = reader.ReadGuid();
			break;
		case "LookupList":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("LookupList", LookupList, reader);
			LookupList.FromJson(reader);
			break;
		case "RelationshipDeleteBehavior":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RelationshipDeleteBehavior"] = reader.ReadEnum<RelationshipDeleteBehaviorType>();
			break;
		case "WebId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WebId"] = reader.ReadGuid();
			break;
		}
		return flag;
	}
}

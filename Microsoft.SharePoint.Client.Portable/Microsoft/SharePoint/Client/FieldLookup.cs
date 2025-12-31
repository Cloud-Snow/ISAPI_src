using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldLookup", ServerTypeId = "{ee47ff61-3260-43a9-be22-829a1fa85b44}")]
public class FieldLookup : Field
{
	[Remote]
	public bool AllowMultipleValues
	{
		get
		{
			CheckUninitializedProperty("AllowMultipleValues");
			return (bool)base.ObjectData.Properties["AllowMultipleValues"];
		}
		set
		{
			base.ObjectData.Properties["AllowMultipleValues"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AllowMultipleValues", value));
			}
		}
	}

	[Remote]
	public bool IsRelationship
	{
		get
		{
			CheckUninitializedProperty("IsRelationship");
			return (bool)base.ObjectData.Properties["IsRelationship"];
		}
		set
		{
			base.ObjectData.Properties["IsRelationship"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsRelationship", value));
			}
		}
	}

	[Remote]
	public string LookupField
	{
		get
		{
			CheckUninitializedProperty("LookupField");
			return (string)base.ObjectData.Properties["LookupField"];
		}
		set
		{
			base.ObjectData.Properties["LookupField"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LookupField", value));
			}
		}
	}

	[Remote]
	public string LookupList
	{
		get
		{
			CheckUninitializedProperty("LookupList");
			return (string)base.ObjectData.Properties["LookupList"];
		}
		set
		{
			base.ObjectData.Properties["LookupList"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LookupList", value));
			}
		}
	}

	[Remote]
	public Guid LookupWebId
	{
		get
		{
			CheckUninitializedProperty("LookupWebId");
			return (Guid)base.ObjectData.Properties["LookupWebId"];
		}
		set
		{
			base.ObjectData.Properties["LookupWebId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LookupWebId", value));
			}
		}
	}

	[Remote]
	public string PrimaryFieldId
	{
		get
		{
			CheckUninitializedProperty("PrimaryFieldId");
			return (string)base.ObjectData.Properties["PrimaryFieldId"];
		}
		set
		{
			base.ObjectData.Properties["PrimaryFieldId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PrimaryFieldId", value));
			}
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
		set
		{
			base.ObjectData.Properties["RelationshipDeleteBehavior"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RelationshipDeleteBehavior", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldLookup(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AllowMultipleValues":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowMultipleValues"] = reader.ReadBoolean();
			break;
		case "IsRelationship":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsRelationship"] = reader.ReadBoolean();
			break;
		case "LookupField":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LookupField"] = reader.ReadString();
			break;
		case "LookupList":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LookupList"] = reader.ReadString();
			break;
		case "LookupWebId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LookupWebId"] = reader.ReadGuid();
			break;
		case "PrimaryFieldId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PrimaryFieldId"] = reader.ReadString();
			break;
		case "RelationshipDeleteBehavior":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RelationshipDeleteBehavior"] = reader.ReadEnum<RelationshipDeleteBehaviorType>();
			break;
		}
		return flag;
	}
}

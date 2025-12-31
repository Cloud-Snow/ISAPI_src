using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldUser", ServerTypeId = "{ebd2fb89-e8a2-46c4-b317-9b2347121765}")]
public class FieldUser : FieldLookup
{
	[Remote]
	public bool AllowDisplay
	{
		get
		{
			CheckUninitializedProperty("AllowDisplay");
			return (bool)base.ObjectData.Properties["AllowDisplay"];
		}
		set
		{
			base.ObjectData.Properties["AllowDisplay"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AllowDisplay", value));
			}
		}
	}

	[Remote]
	public bool Presence
	{
		get
		{
			CheckUninitializedProperty("Presence");
			return (bool)base.ObjectData.Properties["Presence"];
		}
		set
		{
			base.ObjectData.Properties["Presence"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Presence", value));
			}
		}
	}

	[Remote]
	public int SelectionGroup
	{
		get
		{
			CheckUninitializedProperty("SelectionGroup");
			return (int)base.ObjectData.Properties["SelectionGroup"];
		}
		set
		{
			base.ObjectData.Properties["SelectionGroup"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SelectionGroup", value));
			}
		}
	}

	[Remote]
	public FieldUserSelectionMode SelectionMode
	{
		get
		{
			CheckUninitializedProperty("SelectionMode");
			return (FieldUserSelectionMode)base.ObjectData.Properties["SelectionMode"];
		}
		set
		{
			base.ObjectData.Properties["SelectionMode"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SelectionMode", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldUser(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AllowDisplay":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowDisplay"] = reader.ReadBoolean();
			break;
		case "Presence":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Presence"] = reader.ReadBoolean();
			break;
		case "SelectionGroup":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SelectionGroup"] = reader.ReadInt32();
			break;
		case "SelectionMode":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SelectionMode"] = reader.ReadEnum<FieldUserSelectionMode>();
			break;
		}
		return flag;
	}
}

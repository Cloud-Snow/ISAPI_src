using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldMultiLineText", ServerTypeId = "{9ae17ecc-11a6-4433-8b51-7ecb865ffe05}")]
public class FieldMultiLineText : Field
{
	[Remote]
	public bool AllowHyperlink
	{
		get
		{
			CheckUninitializedProperty("AllowHyperlink");
			return (bool)base.ObjectData.Properties["AllowHyperlink"];
		}
		set
		{
			base.ObjectData.Properties["AllowHyperlink"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AllowHyperlink", value));
			}
		}
	}

	[Remote]
	public bool AppendOnly
	{
		get
		{
			CheckUninitializedProperty("AppendOnly");
			return (bool)base.ObjectData.Properties["AppendOnly"];
		}
		set
		{
			base.ObjectData.Properties["AppendOnly"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AppendOnly", value));
			}
		}
	}

	[Remote]
	public int NumberOfLines
	{
		get
		{
			CheckUninitializedProperty("NumberOfLines");
			return (int)base.ObjectData.Properties["NumberOfLines"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value < 1)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
				if (value > 1000)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["NumberOfLines"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "NumberOfLines", value));
			}
		}
	}

	[Remote]
	public bool RestrictedMode
	{
		get
		{
			CheckUninitializedProperty("RestrictedMode");
			return (bool)base.ObjectData.Properties["RestrictedMode"];
		}
		set
		{
			base.ObjectData.Properties["RestrictedMode"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RestrictedMode", value));
			}
		}
	}

	[Remote]
	public bool RichText
	{
		get
		{
			CheckUninitializedProperty("RichText");
			return (bool)base.ObjectData.Properties["RichText"];
		}
		set
		{
			base.ObjectData.Properties["RichText"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RichText", value));
			}
		}
	}

	[Remote]
	public bool WikiLinking
	{
		get
		{
			CheckUninitializedProperty("WikiLinking");
			return (bool)base.ObjectData.Properties["WikiLinking"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldMultiLineText(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AllowHyperlink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowHyperlink"] = reader.ReadBoolean();
			break;
		case "AppendOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AppendOnly"] = reader.ReadBoolean();
			break;
		case "NumberOfLines":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NumberOfLines"] = reader.ReadInt32();
			break;
		case "RestrictedMode":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RestrictedMode"] = reader.ReadBoolean();
			break;
		case "RichText":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RichText"] = reader.ReadBoolean();
			break;
		case "WikiLinking":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WikiLinking"] = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}

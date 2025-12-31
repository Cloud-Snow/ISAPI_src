using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.LabelMatchInformation", ServerTypeId = "{61a1d689-2744-4ea3-a88b-c95bee9803aa}")]
public class LabelMatchInformation : ClientObject
{
	[Remote]
	public bool DefaultLabelOnly
	{
		get
		{
			CheckUninitializedProperty("DefaultLabelOnly");
			return (bool)base.ObjectData.Properties["DefaultLabelOnly"];
		}
		set
		{
			base.ObjectData.Properties["DefaultLabelOnly"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultLabelOnly", value));
			}
		}
	}

	[Remote]
	public bool ExcludeKeyword
	{
		get
		{
			CheckUninitializedProperty("ExcludeKeyword");
			return (bool)base.ObjectData.Properties["ExcludeKeyword"];
		}
		set
		{
			base.ObjectData.Properties["ExcludeKeyword"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ExcludeKeyword", value));
			}
		}
	}

	[Remote]
	public int Lcid
	{
		get
		{
			CheckUninitializedProperty("Lcid");
			return (int)base.ObjectData.Properties["Lcid"];
		}
		set
		{
			base.ObjectData.Properties["Lcid"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Lcid", value));
			}
		}
	}

	[Remote]
	public int ResultCollectionSize
	{
		get
		{
			CheckUninitializedProperty("ResultCollectionSize");
			return (int)base.ObjectData.Properties["ResultCollectionSize"];
		}
		set
		{
			base.ObjectData.Properties["ResultCollectionSize"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ResultCollectionSize", value));
			}
		}
	}

	[Remote]
	public StringMatchOption StringMatchOption
	{
		get
		{
			CheckUninitializedProperty("StringMatchOption");
			return (StringMatchOption)base.ObjectData.Properties["StringMatchOption"];
		}
		set
		{
			base.ObjectData.Properties["StringMatchOption"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "StringMatchOption", value));
			}
		}
	}

	[Remote]
	public string TermLabel
	{
		get
		{
			CheckUninitializedProperty("TermLabel");
			return (string)base.ObjectData.Properties["TermLabel"];
		}
		set
		{
			base.ObjectData.Properties["TermLabel"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TermLabel", value));
			}
		}
	}

	[Remote]
	public bool TrimDeprecated
	{
		get
		{
			CheckUninitializedProperty("TrimDeprecated");
			return (bool)base.ObjectData.Properties["TrimDeprecated"];
		}
		set
		{
			base.ObjectData.Properties["TrimDeprecated"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TrimDeprecated", value));
			}
		}
	}

	[Remote]
	public bool TrimUnavailable
	{
		get
		{
			CheckUninitializedProperty("TrimUnavailable");
			return (bool)base.ObjectData.Properties["TrimUnavailable"];
		}
		set
		{
			base.ObjectData.Properties["TrimUnavailable"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TrimUnavailable", value));
			}
		}
	}

	public LabelMatchInformation(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{61a1d689-2744-4ea3-a88b-c95bee9803aa}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public LabelMatchInformation(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "DefaultLabelOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultLabelOnly"] = reader.ReadBoolean();
			break;
		case "ExcludeKeyword":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ExcludeKeyword"] = reader.ReadBoolean();
			break;
		case "Lcid":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Lcid"] = reader.ReadInt32();
			break;
		case "ResultCollectionSize":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ResultCollectionSize"] = reader.ReadInt32();
			break;
		case "StringMatchOption":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StringMatchOption"] = reader.ReadEnum<StringMatchOption>();
			break;
		case "TermLabel":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TermLabel"] = reader.ReadString();
			break;
		case "TrimDeprecated":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TrimDeprecated"] = reader.ReadBoolean();
			break;
		case "TrimUnavailable":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TrimUnavailable"] = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}

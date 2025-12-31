using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.CustomPropertyMatchInformation", ServerTypeId = "{56747951-df44-4bed-bf36-2b3bddf587f9}")]
public class CustomPropertyMatchInformation : ClientObject
{
	[Remote]
	public string CustomPropertyName
	{
		get
		{
			CheckUninitializedProperty("CustomPropertyName");
			return (string)base.ObjectData.Properties["CustomPropertyName"];
		}
		set
		{
			base.ObjectData.Properties["CustomPropertyName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CustomPropertyName", value));
			}
		}
	}

	[Remote]
	public string CustomPropertyValue
	{
		get
		{
			CheckUninitializedProperty("CustomPropertyValue");
			return (string)base.ObjectData.Properties["CustomPropertyValue"];
		}
		set
		{
			base.ObjectData.Properties["CustomPropertyValue"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CustomPropertyValue", value));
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

	public CustomPropertyMatchInformation(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{56747951-df44-4bed-bf36-2b3bddf587f9}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public CustomPropertyMatchInformation(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CustomPropertyName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CustomPropertyName"] = reader.ReadString();
			break;
		case "CustomPropertyValue":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CustomPropertyValue"] = reader.ReadString();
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
		case "TrimUnavailable":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TrimUnavailable"] = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}

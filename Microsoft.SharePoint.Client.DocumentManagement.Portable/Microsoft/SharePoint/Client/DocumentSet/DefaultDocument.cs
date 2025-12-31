using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DocumentSet;

[ScriptType("SP.DocumentSet.DefaultDocument", ServerTypeId = "{3857fb61-5135-4f22-91ae-f5dd7bf7a3a9}")]
public class DefaultDocument : ClientObject
{
	[Remote]
	public ContentTypeId ContentTypeId
	{
		get
		{
			CheckUninitializedProperty("ContentTypeId");
			return (ContentTypeId)base.ObjectData.Properties["ContentTypeId"];
		}
		set
		{
			if (base.Context.ValidateOnClient && value != null && value.StringValue == null)
			{
				throw ClientUtility.CreateArgumentNullException("value.StringValue");
			}
			base.ObjectData.Properties["ContentTypeId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ContentTypeId", value));
			}
		}
	}

	[Remote]
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public DefaultDocument(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ContentTypeId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ContentTypeId"] = reader.Read<ContentTypeId>();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		}
		return flag;
	}
}

using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.UserProfiles;

[ScriptType("SP.UserProfiles.FollowedItemData", ServerTypeId = "{bfc2a2ac-07cd-4d35-aae1-9bc7d41da9ce}")]
public class FollowedItemData : ClientObject
{
	[Remote]
	public IDictionary<string, object> Properties
	{
		get
		{
			CheckUninitializedProperty("Properties");
			return (IDictionary<string, object>)base.ObjectData.Properties["Properties"];
		}
	}

	public FollowedItemData(ClientRuntimeContext context, IDictionary<string, object> props)
		: this(context, new ObjectPathConstructor(context, "{bfc2a2ac-07cd-4d35-aae1-9bc7d41da9ce}", new object[1] { props }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FollowedItemData(ClientRuntimeContext context, ObjectPath objectPath)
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
		string text;
		if ((text = peekedName) != null && text == "Properties")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Properties"] = reader.ReadDictionary<object>();
		}
		return flag;
	}
}

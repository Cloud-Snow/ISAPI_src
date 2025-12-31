using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.Runtime;

[ScriptType("SP.BusinessData.Runtime.Subscription", ServerTypeId = "{69aa7dd9-23a0-4e20-9464-0749fc0e6406}")]
public sealed class Subscription : ClientObject
{
	[Remote]
	public string Hash
	{
		get
		{
			CheckUninitializedProperty("Hash");
			return (string)base.ObjectData.Properties["Hash"];
		}
	}

	[Remote]
	public IDictionary<string, object> ID
	{
		get
		{
			CheckUninitializedProperty("ID");
			return (IDictionary<string, object>)base.ObjectData.Properties["ID"];
		}
	}

	public Subscription(ClientRuntimeContext context, IDictionary<string, object> id, string hash)
		: this(context, new ObjectPathConstructor(context, "{69aa7dd9-23a0-4e20-9464-0749fc0e6406}", new object[2] { id, hash }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Subscription(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Hash":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Hash"] = reader.ReadString();
			break;
		case "ID":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ID"] = reader.ReadDictionary<object>();
			break;
		}
		return flag;
	}
}

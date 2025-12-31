using System.ComponentModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.MetadataModel;

[ScriptType("SP.BusinessData.TypeDescriptor", ServerTypeId = "{d981a4b4-5fbd-4c46-9101-5c5e67d4ab3b}")]
public sealed class TypeDescriptor : ClientObject
{
	[Remote]
	public bool ContainsReadOnly
	{
		get
		{
			CheckUninitializedProperty("ContainsReadOnly");
			return (bool)base.ObjectData.Properties["ContainsReadOnly"];
		}
	}

	[Remote]
	public bool IsCollection
	{
		get
		{
			CheckUninitializedProperty("IsCollection");
			return (bool)base.ObjectData.Properties["IsCollection"];
		}
	}

	[Remote]
	public bool IsReadOnly
	{
		get
		{
			CheckUninitializedProperty("IsReadOnly");
			return (bool)base.ObjectData.Properties["IsReadOnly"];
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

	[Remote]
	public string TypeName
	{
		get
		{
			CheckUninitializedProperty("TypeName");
			return (string)base.ObjectData.Properties["TypeName"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TypeDescriptor(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ContainsReadOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ContainsReadOnly"] = reader.ReadBoolean();
			break;
		case "IsCollection":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsCollection"] = reader.ReadBoolean();
			break;
		case "IsReadOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsReadOnly"] = reader.ReadBoolean();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "TypeName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TypeName"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public ClientResult<bool> ContainsLocalizedDisplayName()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ContainsLocalizedDisplayName", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<string> GetLocalizedDisplayName()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetLocalizedDisplayName", null);
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<string> GetDefaultDisplayName()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetDefaultDisplayName", null);
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<bool> IsRoot()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "IsRoot", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<bool> IsLeaf()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "IsLeaf", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public TypeDescriptorCollection GetChildTypeDescriptors()
	{
		ClientRuntimeContext context = base.Context;
		return new TypeDescriptorCollection(context, new ObjectPathMethod(context, base.Path, "GetChildTypeDescriptors", null));
	}

	[Remote]
	public TypeDescriptor GetParentTypeDescriptor()
	{
		ClientRuntimeContext context = base.Context;
		return new TypeDescriptor(context, new ObjectPathMethod(context, base.Path, "GetParentTypeDescriptor", null));
	}
}

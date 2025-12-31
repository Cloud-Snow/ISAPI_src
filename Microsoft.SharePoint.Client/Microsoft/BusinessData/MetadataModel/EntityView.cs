using System.ComponentModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.MetadataModel;

[ScriptType("SP.BusinessData.EntityView", ServerTypeId = "{971264eb-8186-4b1d-9fb0-f3f9d2bdfb66}")]
public sealed class EntityView : ClientObject
{
	[Remote]
	public EntityFieldCollection Fields
	{
		get
		{
			EntityFieldCollection entityFieldCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Fields", out var value))
			{
				entityFieldCollection = (EntityFieldCollection)value;
			}
			else
			{
				entityFieldCollection = new EntityFieldCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Fields"));
				base.ObjectData.ClientObjectProperties["Fields"] = entityFieldCollection;
			}
			return entityFieldCollection;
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
	public string RelatedSpecificFinderName
	{
		get
		{
			CheckUninitializedProperty("RelatedSpecificFinderName");
			return (string)base.ObjectData.Properties["RelatedSpecificFinderName"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public EntityView(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Fields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Fields", Fields, reader);
			Fields.FromJson(reader);
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "RelatedSpecificFinderName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RelatedSpecificFinderName"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public EntityFieldValueDictionary GetDefaultValues()
	{
		ClientRuntimeContext context = base.Context;
		return new EntityFieldValueDictionary(context, new ObjectPathMethod(context, base.Path, "GetDefaultValues", null));
	}

	[Remote]
	public ClientResult<string> GetXmlSchema()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetXmlSchema", null);
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public TypeDescriptor GetTypeDescriptor(string fieldDotNotation)
	{
		ClientRuntimeContext context = base.Context;
		return new TypeDescriptor(context, new ObjectPathMethod(context, base.Path, "GetTypeDescriptor", new object[1] { fieldDotNotation }));
	}

	[Remote]
	public ClientResult<string> GetType(string fieldDotNotation)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetType", new object[1] { fieldDotNotation });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}

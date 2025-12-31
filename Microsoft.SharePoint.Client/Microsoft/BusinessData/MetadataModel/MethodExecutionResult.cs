using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.MetadataModel;

[ScriptType("SP.BusinessData.MethodExecutionResult", ServerTypeId = "{ea36af83-3d6a-4ae3-9eb1-4ed8e85eb179}")]
public class MethodExecutionResult : ClientObject
{
	[Remote]
	public ReturnParameterCollection ReturnParameterCollection
	{
		get
		{
			ReturnParameterCollection returnParameterCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ReturnParameterCollection", out var value))
			{
				returnParameterCollection = (ReturnParameterCollection)value;
			}
			else
			{
				returnParameterCollection = new ReturnParameterCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ReturnParameterCollection"));
				base.ObjectData.ClientObjectProperties["ReturnParameterCollection"] = returnParameterCollection;
			}
			return returnParameterCollection;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MethodExecutionResult(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "ReturnParameterCollection")
		{
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ReturnParameterCollection", ReturnParameterCollection, reader);
			ReturnParameterCollection.FromJson(reader);
		}
		return flag;
	}
}

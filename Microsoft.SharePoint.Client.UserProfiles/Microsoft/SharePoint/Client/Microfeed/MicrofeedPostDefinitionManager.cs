using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedPostDefinitionManager", ServerTypeId = "{920620dc-6444-4a81-8961-34327a33966a}")]
public class MicrofeedPostDefinitionManager : ClientObject
{
	public MicrofeedPostDefinitionManager(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{920620dc-6444-4a81-8961-34327a33966a}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MicrofeedPostDefinitionManager(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public ClientResult<MicrofeedPostDefinition> GetMicrofeedPostDefinition(string definitionName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetMicrofeedPostDefinition", new object[1] { definitionName });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedPostDefinition> clientResult = new ClientResult<MicrofeedPostDefinition>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public IList<MicrofeedPostDefinition> GetMicrofeedPostDefinitions()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetMicrofeedPostDefinitions", null);
		context.AddQuery(clientAction);
		IList<MicrofeedPostDefinition> list = new List<MicrofeedPostDefinition>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<MicrofeedPostDefinition>(list));
		return list;
	}

	[Remote]
	public ClientResult<MicrofeedPostDefinition> NewMicrofeedPostDefinition(string definitionName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "NewMicrofeedPostDefinition", new object[1] { definitionName });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedPostDefinition> clientResult = new ClientResult<MicrofeedPostDefinition>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedPostDefinition> UpdateMicrofeedPostDefinition(MicrofeedPostDefinition postDefinition)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "UpdateMicrofeedPostDefinition", new object[1] { postDefinition });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedPostDefinition> clientResult = new ClientResult<MicrofeedPostDefinition>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<bool> DeleteMicrofeedPostDefinition(MicrofeedPostDefinition postDefinition)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "DeleteMicrofeedPostDefinition", new object[1] { postDefinition });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}

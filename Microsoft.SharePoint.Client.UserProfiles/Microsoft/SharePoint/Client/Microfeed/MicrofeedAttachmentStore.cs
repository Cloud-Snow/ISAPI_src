using System.ComponentModel;
using System.IO;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedAttachmentStore", ServerTypeId = "{a35aff9e-fa7c-4366-83cc-3eb9a13eecf5}")]
public class MicrofeedAttachmentStore : ClientObject
{
	public MicrofeedAttachmentStore(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{a35aff9e-fa7c-4366-83cc-3eb9a13eecf5}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MicrofeedAttachmentStore(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public ClientArrayResult<string> PutImage(Stream imageData)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "PutImage", new object[1] { imageData });
		context.AddQuery(clientAction);
		ClientArrayResult<string> clientArrayResult = new ClientArrayResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientArrayResult);
		return clientArrayResult;
	}

	[Remote]
	public ClientResult<Stream> GetImage(string imageUrl, string key, string iv)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetImage", new object[3] { imageUrl, key, iv });
		context.AddQuery(clientAction);
		ClientResult<Stream> clientResult = new ClientResult<Stream>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientArrayResult<string> PutFile(string originalFileName, Stream fileData)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "PutFile", new object[2] { originalFileName, fileData });
		context.AddQuery(clientAction);
		ClientArrayResult<string> clientArrayResult = new ClientArrayResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientArrayResult);
		return clientArrayResult;
	}

	[Remote]
	public ClientResult<MicrofeedLink> PreProcessAttachment(MicrofeedLink link)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "PreProcessAttachment", new object[1] { link });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedLink> clientResult = new ClientResult<MicrofeedLink>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void DeletePreProcessedAttachment(string attachmentUri)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeletePreProcessedAttachment", new object[1] { attachmentUri });
		context.AddQuery(query);
	}
}

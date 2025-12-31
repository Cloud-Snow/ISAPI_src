using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DocumentSet;

[ScriptType("SP.DocumentSet.DefaultDocumentCollection", ServerTypeId = "{36d215c9-7f02-426f-9689-e08bea511d74}")]
public class DefaultDocumentCollection : ClientObjectCollection<DefaultDocument>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public DefaultDocumentCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public DefaultDocument Add(string name, ContentTypeId ctId, byte[] content)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && ctId != null && ctId.StringValue == null)
		{
			throw ClientUtility.CreateArgumentNullException("ctId.StringValue");
		}
		return new DefaultDocument(context, new ObjectPathMethod(context, base.Path, "Add", new object[3] { name, ctId, content }));
	}

	[Remote]
	public ClientResult<bool> ChangeContentTypeForDocument(string name, ContentTypeId contentTypeId)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && contentTypeId != null && contentTypeId.StringValue == null)
		{
			throw ClientUtility.CreateArgumentNullException("contentTypeId.StringValue");
		}
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ChangeContentTypeForDocument", new object[2] { name, contentTypeId });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void Remove(string name)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Remove", new object[1] { name });
		context.AddQuery(query);
	}
}

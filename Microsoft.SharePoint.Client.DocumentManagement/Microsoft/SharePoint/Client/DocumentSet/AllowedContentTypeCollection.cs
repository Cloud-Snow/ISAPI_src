using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DocumentSet;

[ScriptType("SP.DocumentSet.AllowedContentTypeCollection", ServerTypeId = "{60664bb3-3d6d-49c5-9573-1d524ee82e34}")]
public class AllowedContentTypeCollection : ClientObjectCollection<ContentTypeId>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public AllowedContentTypeCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void Add(ContentTypeId ctId)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && ctId != null && ctId.StringValue == null)
		{
			throw ClientUtility.CreateArgumentNullException("ctId.StringValue");
		}
		ClientAction query = new ClientActionInvokeMethod(this, "Add", new object[1] { ctId });
		context.AddQuery(query);
	}

	[Remote]
	public void Remove(ContentTypeId ctId)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && ctId != null && ctId.StringValue == null)
		{
			throw ClientUtility.CreateArgumentNullException("ctId.StringValue");
		}
		ClientAction query = new ClientActionInvokeMethod(this, "Remove", new object[1] { ctId });
		context.AddQuery(query);
	}
}

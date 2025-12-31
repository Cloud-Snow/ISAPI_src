using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AttachmentCollection", ServerTypeId = "{f4e86471-7dab-4b47-b061-50a40e27140e}")]
public sealed class AttachmentCollection : ClientObjectCollection<Attachment>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public AttachmentCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public Attachment Add(AttachmentCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && parameters == null)
		{
			throw ClientUtility.CreateArgumentNullException("parameters");
		}
		Attachment attachment = new Attachment(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		AddChild(attachment);
		return attachment;
	}

	[Remote]
	public Attachment GetByFileName(string fileName)
	{
		ClientRuntimeContext context = base.Context;
		return new Attachment(context, new ObjectPathMethod(context, base.Path, "GetByFileName", new object[1] { fileName }));
	}
}

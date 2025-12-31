using System;
using System.ComponentModel;
using System.IO;

namespace Microsoft.SharePoint.Client.DocumentSet;

[ScriptType("SP.DocumentSet.DocumentSet", ServerTypeId = "{e32a87f7-b866-407d-971d-027ed940d50f}")]
public class DocumentSet : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public DocumentSet(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public static DocumentSet GetDocumentSet(ClientRuntimeContext context, Folder folder)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && folder == null)
		{
			throw ClientUtility.CreateArgumentNullException("folder");
		}
		return new DocumentSet(context, new ObjectPathStaticMethod(context, "{e32a87f7-b866-407d-971d-027ed940d50f}", "GetDocumentSet", new object[1] { folder }));
	}

	[Remote]
	public static ClientResult<string> Create(ClientRuntimeContext context, Folder parentFolder, string name, ContentTypeId ctid)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (parentFolder == null)
			{
				throw ClientUtility.CreateArgumentNullException("parentFolder");
			}
			if (name != null && name.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("name");
			}
			if (ctid == null)
			{
				throw ClientUtility.CreateArgumentNullException("ctid");
			}
			if (ctid != null && ctid.StringValue == null)
			{
				throw ClientUtility.CreateArgumentNullException("ctid.StringValue");
			}
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{e32a87f7-b866-407d-971d-027ed940d50f}", "Create", new object[3] { parentFolder, name, ctid });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<Stream> ExportDocumentSet()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ExportDocumentSet", null);
		context.AddQuery(clientAction);
		ClientResult<Stream> clientResult = new ClientResult<Stream>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static DocumentSet ImportDocumentSet(ClientRuntimeContext context, Stream archiveStream, string archiveName, Folder parentFolder, ContentTypeId docsetContentTypeId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (archiveStream == null)
			{
				throw ClientUtility.CreateArgumentNullException("archiveStream");
			}
			if (archiveName != null && archiveName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("archiveName");
			}
			if (parentFolder == null)
			{
				throw ClientUtility.CreateArgumentNullException("parentFolder");
			}
			if (docsetContentTypeId == null)
			{
				throw ClientUtility.CreateArgumentNullException("docsetContentTypeId");
			}
			if (docsetContentTypeId != null && docsetContentTypeId.StringValue == null)
			{
				throw ClientUtility.CreateArgumentNullException("docsetContentTypeId.StringValue");
			}
		}
		return new DocumentSet(context, new ObjectPathStaticMethod(context, "{e32a87f7-b866-407d-971d-027ed940d50f}", "ImportDocumentSet", new object[4] { archiveStream, archiveName, parentFolder, docsetContentTypeId }));
	}
}

using System.ComponentModel;
using System.IO;

namespace Microsoft.SharePoint.Client.UserProfiles;

[ScriptType("SP.UserProfiles.ProfileImageStore", ServerTypeId = "{bf44b08e-8b09-4a8f-af01-9492b8785d94}")]
public class ProfileImageStore : ClientObject
{
	public ProfileImageStore(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{bf44b08e-8b09-4a8f-af01-9492b8785d94}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ProfileImageStore(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public ClientArrayResult<string> SaveUploadedFile(int profileType, string fileNamePrefix, bool isFeedAttachment, string clientFilePath, int fileSize, Stream fileStream)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "SaveUploadedFile", new object[6] { profileType, fileNamePrefix, isFeedAttachment, clientFilePath, fileSize, fileStream });
		context.AddQuery(clientAction);
		ClientArrayResult<string> clientArrayResult = new ClientArrayResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientArrayResult);
		return clientArrayResult;
	}
}

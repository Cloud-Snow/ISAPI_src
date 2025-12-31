using System;
using System.ComponentModel;
using System.IO;
using Microsoft.SharePoint.Client.DocumentSet;

namespace Microsoft.SharePoint.Client.Video;

[ScriptType("SP.Video.VideoSet", ServerTypeId = "{999f0b44-5022-4c04-a0c3-d0705e44395f}")]
public class VideoSet : Microsoft.SharePoint.Client.DocumentSet.DocumentSet
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public VideoSet(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public static ClientResult<string> CreateVideo(ClientRuntimeContext context, Folder parentFolder, string name, ContentTypeId ctid)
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
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{999f0b44-5022-4c04-a0c3-d0705e44395f}", "CreateVideo", new object[3] { parentFolder, name, ctid });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<string> UploadVideo(ClientRuntimeContext context, List list, string fileName, Stream file, bool overwriteIfExists, string parentFolderPath)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (list == null)
			{
				throw ClientUtility.CreateArgumentNullException("list");
			}
			if (fileName == null)
			{
				throw ClientUtility.CreateArgumentNullException("fileName");
			}
			if (fileName != null && fileName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("fileName");
			}
			if (file == null)
			{
				throw ClientUtility.CreateArgumentNullException("file");
			}
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{999f0b44-5022-4c04-a0c3-d0705e44395f}", "UploadVideo", new object[5] { list, fileName, file, overwriteIfExists, parentFolderPath });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<string> GetEmbedCode(ClientRuntimeContext context, string videoPath, EmbedCodeConfiguration properties)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (videoPath == null)
			{
				throw ClientUtility.CreateArgumentNullException("videoPath");
			}
			if (videoPath != null && videoPath.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("videoPath");
			}
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{999f0b44-5022-4c04-a0c3-d0705e44395f}", "GetEmbedCode", new object[2] { videoPath, properties });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ListItem MigrateVideo(ClientRuntimeContext context, File videoFile)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && videoFile == null)
		{
			throw ClientUtility.CreateArgumentNullException("videoFile");
		}
		return new ListItem(context, new ObjectPathStaticMethod(context, "{999f0b44-5022-4c04-a0c3-d0705e44395f}", "MigrateVideo", new object[1] { videoFile }));
	}
}

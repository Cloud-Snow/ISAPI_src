using System;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.MoveCopyUtil", ServerTypeId = "{c668c5ca-bbdd-435f-8008-502f3180cf20}")]
public static class MoveCopyUtil
{
	[Remote]
	public static void MoveFile(ClientRuntimeContext context, string srcUrl, string destUrl)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (srcUrl == null)
			{
				throw ClientUtility.CreateArgumentNullException("srcUrl");
			}
			if (srcUrl != null && !Uri.TryCreate(srcUrl, UriKind.Absolute, out var _))
			{
				throw ClientUtility.CreateArgumentException("srcUrl");
			}
			if (destUrl == null)
			{
				throw ClientUtility.CreateArgumentNullException("destUrl");
			}
			if (destUrl != null && !Uri.TryCreate(destUrl, UriKind.Absolute, out var _))
			{
				throw ClientUtility.CreateArgumentException("destUrl");
			}
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{c668c5ca-bbdd-435f-8008-502f3180cf20}", "MoveFile", new object[2] { srcUrl, destUrl });
		context.AddQuery(query);
	}

	[Remote]
	public static void CopyFile(ClientRuntimeContext context, string srcUrl, string destUrl)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (srcUrl == null)
			{
				throw ClientUtility.CreateArgumentNullException("srcUrl");
			}
			if (srcUrl != null && !Uri.TryCreate(srcUrl, UriKind.Absolute, out var _))
			{
				throw ClientUtility.CreateArgumentException("srcUrl");
			}
			if (destUrl == null)
			{
				throw ClientUtility.CreateArgumentNullException("destUrl");
			}
			if (destUrl != null && !Uri.TryCreate(destUrl, UriKind.Absolute, out var _))
			{
				throw ClientUtility.CreateArgumentException("destUrl");
			}
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{c668c5ca-bbdd-435f-8008-502f3180cf20}", "CopyFile", new object[2] { srcUrl, destUrl });
		context.AddQuery(query);
	}

	[Remote]
	public static void MoveFolder(ClientRuntimeContext context, string srcUrl, string destUrl)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (srcUrl == null)
			{
				throw ClientUtility.CreateArgumentNullException("srcUrl");
			}
			if (srcUrl != null && !Uri.TryCreate(srcUrl, UriKind.Absolute, out var _))
			{
				throw ClientUtility.CreateArgumentException("srcUrl");
			}
			if (destUrl == null)
			{
				throw ClientUtility.CreateArgumentNullException("destUrl");
			}
			if (destUrl != null && !Uri.TryCreate(destUrl, UriKind.Absolute, out var _))
			{
				throw ClientUtility.CreateArgumentException("destUrl");
			}
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{c668c5ca-bbdd-435f-8008-502f3180cf20}", "MoveFolder", new object[2] { srcUrl, destUrl });
		context.AddQuery(query);
	}

	[Remote]
	public static void CopyFolder(ClientRuntimeContext context, string srcUrl, string destUrl)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (srcUrl == null)
			{
				throw ClientUtility.CreateArgumentNullException("srcUrl");
			}
			if (srcUrl != null && !Uri.TryCreate(srcUrl, UriKind.Absolute, out var _))
			{
				throw ClientUtility.CreateArgumentException("srcUrl");
			}
			if (destUrl == null)
			{
				throw ClientUtility.CreateArgumentNullException("destUrl");
			}
			if (destUrl != null && !Uri.TryCreate(destUrl, UriKind.Absolute, out var _))
			{
				throw ClientUtility.CreateArgumentException("destUrl");
			}
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{c668c5ca-bbdd-435f-8008-502f3180cf20}", "CopyFolder", new object[2] { srcUrl, destUrl });
		context.AddQuery(query);
	}
}

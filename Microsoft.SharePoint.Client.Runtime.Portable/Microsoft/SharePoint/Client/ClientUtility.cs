using System;
using System.IO;
using System.Net;
using System.Reflection;
using System.Threading.Tasks;

namespace Microsoft.SharePoint.Client;

public static class ClientUtility
{
	public static Exception CreateArgumentException(string argumentName)
	{
		return new ArgumentException(Resources.GetString("ArgumentExceptionMessage", argumentName));
	}

	public static Exception CreateArgumentNullException(string argumentName)
	{
		return new ArgumentNullException(argumentName, Resources.GetString("ArgumentNullExceptionMessage", argumentName));
	}

	internal static bool IsAssignableFrom(Type type, Type from)
	{
		if ((object)type == null)
		{
			throw new ArgumentNullException("type");
		}
		if ((object)from == null)
		{
			throw new ArgumentNullException("from");
		}
		return type.GetTypeInfo().IsAssignableFrom(from.GetTypeInfo());
	}

	internal static bool DefinedRemoteAttribute(MemberInfo member)
	{
		return member.IsDefined(typeof(RemoteAttribute)) || member.IsDefined(typeof(PseudoRemoteAttribute));
	}

	internal static Task<Stream> GetRequestStreamTask(HttpWebRequest request)
	{
		return Task.Factory.FromAsync((Func<AsyncCallback, object, IAsyncResult>)request.BeginGetRequestStream, (Func<IAsyncResult, Stream>)request.EndGetRequestStream, (object)null);
	}

	internal static Task<WebResponse> GetResponseTask(HttpWebRequest request)
	{
		return Task.Factory.FromAsync((Func<AsyncCallback, object, IAsyncResult>)request.BeginGetResponse, (Func<IAsyncResult, WebResponse>)request.EndGetResponse, (object)null);
	}
}

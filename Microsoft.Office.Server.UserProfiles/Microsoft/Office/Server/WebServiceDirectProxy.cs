using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Web;
using System.Web.Hosting;
using System.Web.Services;
using System.Xml.Serialization;

namespace Microsoft.Office.Server;

internal abstract class WebServiceDirectProxy : IDisposable
{
	private class WebMethodInfo
	{
		private static ConcurrentDictionary<string, XmlSerializer> serializers = new ConcurrentDictionary<string, XmlSerializer>();

		private MethodInfo method;

		private XmlSerializer callSerializer;

		private XmlSerializer callDeserializer;

		private XmlSerializer returnSerializer;

		private XmlSerializer returnDeserializer;

		internal WebMethodInfo(string defaultNamespace, MethodInfo serverMethod, MethodInfo clientMethod)
		{
			ParameterInfo[] parameters = serverMethod.GetParameters();
			ParameterInfo[] parameters2 = clientMethod.GetParameters();
			if (parameters.Length != parameters2.Length)
			{
				throw new InvalidOperationException();
			}
			Type[] array = new Type[parameters.Length];
			Type[] array2 = new Type[parameters.Length];
			for (int i = 0; i < parameters.Length; i = checked(i + 1))
			{
				ParameterInfo parameterInfo = parameters[i];
				ParameterInfo parameterInfo2 = parameters2[i];
				if (parameterInfo.IsOut || parameterInfo2.IsOut)
				{
					throw new InvalidOperationException();
				}
				array[i] = parameterInfo.ParameterType;
				array2[i] = parameterInfo2.ParameterType;
			}
			callSerializer = CreateCallSerializer(array2, defaultNamespace);
			callDeserializer = CreateCallSerializer(array, defaultNamespace);
			if (clientMethod.ReturnType != serverMethod.ReturnType)
			{
				returnSerializer = CreateReturnSerializer(serverMethod.ReturnType, defaultNamespace);
				returnDeserializer = CreateReturnSerializer(clientMethod.ReturnType, defaultNamespace);
			}
			method = serverMethod;
		}

		internal object Invoke(object webServiceInstance, object[] args)
		{
			using MemoryStream memoryStream = new MemoryStream();
			callSerializer.Serialize(memoryStream, args);
			memoryStream.Position = 0L;
			object[] parameters = (object[])callDeserializer.Deserialize(memoryStream);
			object obj = method.Invoke(webServiceInstance, parameters);
			if (obj != null && returnSerializer != null)
			{
				memoryStream.Position = 0L;
				returnSerializer.Serialize(memoryStream, obj);
				memoryStream.SetLength(memoryStream.Position);
				memoryStream.Position = 0L;
				obj = returnDeserializer.Deserialize(memoryStream);
			}
			return obj;
		}

		private static string GenerateKey(Type[] callTypes, string defaultNamespace)
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(defaultNamespace);
			foreach (Type type in callTypes)
			{
				stringBuilder.Append(".");
				stringBuilder.Append(type.FullName);
			}
			return stringBuilder.ToString();
		}

		private static XmlSerializer CreateCallSerializer(Type[] callTypes, string defaultNamespace)
		{
			int num = 3;
			while (true)
			{
				try
				{
					string key = GenerateKey(callTypes, defaultNamespace);
					return serializers.GetOrAdd(key, (string s) => new XmlSerializer(typeof(object[]), null, callTypes, null, defaultNamespace));
				}
				catch (InvalidOperationException)
				{
					if (num == 0)
					{
						throw;
					}
					Thread.Sleep(100 / num);
				}
				num = checked(num - 1);
			}
		}

		private static XmlSerializer CreateReturnSerializer(Type returnType, string defaultNamespace)
		{
			int num = 3;
			while (true)
			{
				try
				{
					return new XmlSerializer(returnType, defaultNamespace);
				}
				catch (InvalidOperationException)
				{
					if (num == 0)
					{
						throw;
					}
					Thread.Sleep(100 / num);
				}
				num = checked(num - 1);
			}
		}
	}

	private class DummyPostWorkerRequest : SimpleWorkerRequest
	{
		private string server;

		private int port;

		private bool isSecure;

		internal DummyPostWorkerRequest(string server, int port, bool isSecure, string appVirtualDir, string page, string query)
			: base(appVirtualDir, Environment.GetEnvironmentVariable("TEMP"), page, query, null)
		{
			this.server = server;
			this.port = port;
			this.isSecure = isSecure;
		}

		public override string GetHttpVerbName()
		{
			return "POST";
		}

		public override int GetLocalPort()
		{
			return port;
		}

		public override string GetKnownRequestHeader(int index)
		{
			if (index == 12)
			{
				return "application/soap+xml";
			}
			return base.GetKnownRequestHeader(index);
		}

		public override string GetServerName()
		{
			return server;
		}

		public override bool IsSecure()
		{
			return isSecure;
		}
	}

	private object webServiceInstance;

	private HttpContext context;

	private string defaultNamespace;

	private IDictionary<string, WebMethodInfo> methods = new Dictionary<string, WebMethodInfo>();

	public WebServiceDirectProxy(string typeName, string assemblyName, Uri uri)
	{
		AssemblyName name = Assembly.GetExecutingAssembly().GetName();
		AssemblyName assemblyName2 = new AssemblyName();
		assemblyName2.Name = assemblyName;
		assemblyName2.Version = name.Version;
		assemblyName2.SetPublicKey(name.GetPublicKey());
		assemblyName2.CultureInfo = name.CultureInfo;
		Assembly assembly = Assembly.Load(assemblyName2);
		InitServiceObject(assembly.GetType(typeName, throwOnError: true));
		InitHttpContext(uri);
	}

	~WebServiceDirectProxy()
	{
		Dispose(disposing: false);
	}

	protected void Dispose(bool disposing)
	{
		if (disposing)
		{
			if (webServiceInstance is IDisposable disposable)
			{
				disposable.Dispose();
			}
			IDisposable disposable2 = null;
		}
	}

	public void Dispose()
	{
		GC.SuppressFinalize(this);
		Dispose(disposing: true);
	}

	private void InitServiceObject(Type webServiceType)
	{
		object[] customAttributes = webServiceType.GetCustomAttributes(typeof(WebServiceAttribute), inherit: false);
		if (customAttributes != null && customAttributes.Length > 0)
		{
			WebServiceAttribute webServiceAttribute = (WebServiceAttribute)customAttributes[0];
			defaultNamespace = webServiceAttribute.Namespace;
		}
		MethodInfo[] array = webServiceType.GetMethods();
		MethodInfo[] array2 = array;
		foreach (MethodInfo methodInfo in array2)
		{
			object[] customAttributes2 = methodInfo.GetCustomAttributes(typeof(WebMethodAttribute), inherit: false);
			if (customAttributes2 != null && customAttributes2.Length != 0)
			{
				WebMethodAttribute webMethodAttribute = (WebMethodAttribute)customAttributes2[0];
				string text = webMethodAttribute.MessageName;
				if (string.IsNullOrEmpty(text))
				{
					text = methodInfo.Name;
				}
				MethodInfo method = GetType().GetMethod(text);
				if (!(method == null))
				{
					methods.Add(text, new WebMethodInfo(defaultNamespace, methodInfo, method));
				}
			}
		}
		ConstructorInfo constructor = webServiceType.GetConstructor(Type.EmptyTypes);
		webServiceInstance = constructor.Invoke(null);
	}

	private void InitHttpContext(Uri uri)
	{
		string text = uri.Query;
		if (!string.IsNullOrEmpty(text) && text[0] == '?')
		{
			text = text.Substring(1);
		}
		string localPath = uri.LocalPath;
		int num = localPath.LastIndexOf('/');
		string appVirtualDir;
		string page;
		if (num < 0)
		{
			appVirtualDir = "/";
			page = localPath;
		}
		else
		{
			appVirtualDir = ((num != 0) ? localPath.Substring(0, num) : "/");
			page = localPath.Substring(checked(num + 1));
		}
		HttpWorkerRequest wr = new DummyPostWorkerRequest(uri.Host, uri.Port, uri.Scheme.EndsWith("s", StringComparison.OrdinalIgnoreCase), appVirtualDir, page, text);
		context = new HttpContext(wr);
		context.User = new WindowsPrincipal(WindowsIdentity.GetCurrent());
		_ = context.Request.ServerVariables["REMOTE_ADDR"];
	}

	protected object Invoke(string methodName, params object[] args)
	{
		HttpContext.Current = context;
		try
		{
			WebMethodInfo webMethodInfo = methods[methodName];
			return webMethodInfo.Invoke(webServiceInstance, args);
		}
		finally
		{
			HttpContext.Current = null;
		}
	}
}

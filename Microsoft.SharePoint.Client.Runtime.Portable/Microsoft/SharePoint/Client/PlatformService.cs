using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Threading.Tasks;

namespace Microsoft.SharePoint.Client;

public abstract class PlatformService
{
	private class DefaultPlatformService : PlatformService
	{
	}

	private static object s_lock = new object();

	private static PlatformService s_instance;

	protected internal virtual string IdcrlServiceEnvironment => null;

	public static PlatformService Instance
	{
		get
		{
			if (s_instance == null)
			{
				lock (s_lock)
				{
					if (s_instance == null)
					{
						Type platformServiceType = GetPlatformServiceType();
						if ((object)platformServiceType == null)
						{
							throw new InvalidOperationException();
						}
						s_instance = Activator.CreateInstance(platformServiceType) as PlatformService;
						if (s_instance == null)
						{
							throw new InvalidOperationException();
						}
						s_instance.Init();
					}
				}
			}
			return s_instance;
		}
	}

	protected virtual void Init()
	{
	}

	protected internal virtual Task<IEnumerable<Assembly>> GetClientTypeAssembliesAsync()
	{
		IEnumerable<Assembly> result = Enumerable.Empty<Assembly>();
		return Task.FromResult(result);
	}

	protected internal virtual void InitWebRequest(ClientRuntimeContext context, HttpWebRequest request)
	{
	}

	protected internal virtual void SendTraceTag(uint tagId, ClientTraceCategory category, ClientTraceLevel traceLevel, string format, params object[] args)
	{
	}

	internal static void CheckPlatformServiceLibrary()
	{
		if (Instance is DefaultPlatformService)
		{
			throw new InvalidOperationException(Resources.GetString("CannotFindPlatformLibrary"));
		}
	}

	private static Assembly GetPlatformServiceAssembly()
	{
		string[] array = new string[3] { "Windows", "WindowsStore", "WindowsPhone" };
		AssemblyName name = typeof(PlatformService).GetTypeInfo().Assembly.GetName();
		Assembly assembly = null;
		for (int i = 0; i < array.Length; i++)
		{
			AssemblyName assemblyRef = new AssemblyName(name.FullName.Replace("Portable", array[i]));
			try
			{
				assembly = Assembly.Load(assemblyRef);
			}
			catch (Exception)
			{
			}
			if ((object)assembly != null)
			{
				break;
			}
		}
		return assembly;
	}

	private static Type GetPlatformServiceType()
	{
		Assembly platformServiceAssembly = GetPlatformServiceAssembly();
		if ((object)platformServiceAssembly == null)
		{
			return typeof(DefaultPlatformService);
		}
		foreach (Type exportedType in platformServiceAssembly.ExportedTypes)
		{
			if (ClientUtility.IsAssignableFrom(typeof(PlatformService), exportedType))
			{
				return exportedType;
			}
		}
		return null;
	}
}

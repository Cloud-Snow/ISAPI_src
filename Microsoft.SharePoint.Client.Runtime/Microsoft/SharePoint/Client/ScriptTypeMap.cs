using System;
using System.Collections.Generic;
using System.Configuration;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Web.Configuration;
using System.Xml;

namespace Microsoft.SharePoint.Client;

internal static class ScriptTypeMap
{
	private class ScriptTypeInfo
	{
		public Type Type;

		public bool ValueObject;

		public ScriptTypeInfo(Type type, bool valueObject)
		{
			Type = type;
			ValueObject = valueObject;
		}
	}

	private const string ElementNameAssemblyName = "AssemblyName";

	private static object s_lock = new object();

	private static volatile bool s_inited;

	private static Dictionary<string, ScriptTypeInfo> s_clientProxies = new Dictionary<string, ScriptTypeInfo>();

	private static Dictionary<Type, ScriptTypeInfo> s_typeToScriptTypeMap = new Dictionary<Type, ScriptTypeInfo>();

	private static Dictionary<string, object> s_loadedAssemblies = new Dictionary<string, object>();

	private static List<IScriptTypeFactory> s_scriptTypeFactories = new List<IScriptTypeFactory>();

	internal static bool IsInited => s_inited;

	internal static void EnsureInited()
	{
		if (s_inited)
		{
			return;
		}
		lock (s_lock)
		{
			if (!s_inited)
			{
				Init();
				s_inited = true;
			}
		}
	}

	private static void Init()
	{
		LoadClientTypeAssemblies();
		Assembly[] assemblies = AppDomain.CurrentDomain.GetAssemblies();
		AppDomain.CurrentDomain.AssemblyLoad += AppDomain_AssemblyLoad;
		Assembly[] array = assemblies;
		foreach (Assembly assembly in array)
		{
			try
			{
				object[] customAttributes = assembly.GetCustomAttributes(typeof(ClientTypeAssemblyAttribute), inherit: false);
				if (customAttributes != null && customAttributes.Length != 0)
				{
					AddClientProxyAssembly(assembly);
				}
			}
			catch (Exception)
			{
			}
		}
	}

	private static bool IsFatalException(Exception ex)
	{
		if (!(ex is AccessViolationException) && !(ex is AppDomainUnloadedException) && !(ex is OutOfMemoryException) && !(ex is StackOverflowException))
		{
			return ex is ThreadAbortException;
		}
		return true;
	}

	private static void LoadClientTypeAssemblies()
	{
		try
		{
			LoadAssembliesDefinedInConfigFile();
		}
		catch (Exception ex)
		{
			if (IsFatalException(ex))
			{
				throw;
			}
		}
		try
		{
			LoadAssembliesDefinedInProgramFiles();
		}
		catch (Exception ex2)
		{
			if (IsFatalException(ex2))
			{
				throw;
			}
		}
	}

	private static void LoadAssembliesDefinedInConfigFile()
	{
		if (!(ConfigurationManager.GetSection("microsoft.sharepoint.client/clientRuntime") is ClientRuntimeConfigurationSection { TypeAssemblies: not null } clientRuntimeConfigurationSection))
		{
			return;
		}
		foreach (AssemblyInfo typeAssembly in clientRuntimeConfigurationSection.TypeAssemblies)
		{
			try
			{
				Assembly.Load(typeAssembly.Assembly);
			}
			catch (Exception ex)
			{
				if (IsFatalException(ex))
				{
					throw;
				}
			}
		}
	}

	private static void LoadAssembliesDefinedInProgramFiles()
	{
		string setupDirectory = ClientUtility.GetSetupDirectory();
		if (string.IsNullOrEmpty(setupDirectory))
		{
			return;
		}
		setupDirectory = Path.Combine(setupDirectory, "TypeAssemblies");
		if (!Directory.Exists(setupDirectory))
		{
			return;
		}
		string[] files = Directory.GetFiles(setupDirectory, "ClientTypeAssembly.*.xml");
		foreach (string path in files)
		{
			try
			{
				using TextReader input = File.OpenText(path);
				XmlDocument xmlDocument = new XmlDocument();
				xmlDocument.Load(XmlReader.Create(input));
				foreach (XmlNode childNode in xmlDocument.DocumentElement.ChildNodes)
				{
					if (childNode.NodeType == XmlNodeType.Element && childNode.Name == "AssemblyName")
					{
						Assembly.Load(childNode.InnerText);
					}
				}
			}
			catch (Exception ex)
			{
				if (IsFatalException(ex))
				{
					throw;
				}
			}
		}
	}

	private static void AppDomain_AssemblyLoad(object sender, AssemblyLoadEventArgs args)
	{
		Assembly loadedAssembly = args.LoadedAssembly;
		object[] customAttributes = loadedAssembly.GetCustomAttributes(typeof(ClientTypeAssemblyAttribute), inherit: false);
		if (customAttributes != null && customAttributes.Length > 0)
		{
			AddClientProxyAssembly(loadedAssembly);
		}
	}

	internal static void AddClientProxyAssembly(Assembly assembly)
	{
		lock (s_lock)
		{
			if (s_loadedAssemblies.ContainsKey(assembly.FullName))
			{
				return;
			}
			Type[] types = assembly.GetTypes();
			foreach (Type type in types)
			{
				if (!type.IsClass)
				{
					continue;
				}
				object[] customAttributes = type.GetCustomAttributes(typeof(ScriptTypeAttribute), inherit: false);
				if (customAttributes.Length <= 0)
				{
					continue;
				}
				ScriptTypeAttribute scriptTypeAttribute = (ScriptTypeAttribute)customAttributes[0];
				if (!string.IsNullOrEmpty(scriptTypeAttribute.ScriptType) && typeof(IFromJson).IsAssignableFrom(type))
				{
					ScriptTypeInfo value = new ScriptTypeInfo(type, scriptTypeAttribute.ValueObject);
					s_clientProxies[scriptTypeAttribute.ScriptType] = value;
					if (!string.IsNullOrEmpty(scriptTypeAttribute.TypeAlias))
					{
						s_clientProxies[scriptTypeAttribute.TypeAlias] = value;
					}
					s_typeToScriptTypeMap[type] = value;
				}
			}
			object[] customAttributes2 = assembly.GetCustomAttributes(typeof(ClientTypeAssemblyAttribute), inherit: false);
			if (customAttributes2 != null || customAttributes2.Length != 0)
			{
				ClientTypeAssemblyAttribute clientTypeAssemblyAttribute = (ClientTypeAssemblyAttribute)customAttributes2[0];
				if (clientTypeAssemblyAttribute.ScriptTypeFactory != null && Activator.CreateInstance(clientTypeAssemblyAttribute.ScriptTypeFactory) is IScriptTypeFactory item)
				{
					s_scriptTypeFactories.Add(item);
				}
			}
			s_loadedAssemblies[assembly.FullName] = null;
		}
	}

	public static Type GetTypeFromScriptType(string scriptType)
	{
		EnsureInited();
		ScriptTypeInfo value = null;
		if (s_clientProxies.TryGetValue(scriptType, out value))
		{
			return value.Type;
		}
		return null;
	}

	public static IFromJson CreateObjectFromScriptType(string scriptType, ClientRuntimeContext context)
	{
		EnsureInited();
		foreach (IScriptTypeFactory s_scriptTypeFactory in s_scriptTypeFactories)
		{
			IFromJson fromJson = s_scriptTypeFactory.CreateObjectFromScriptType(scriptType, context);
			if (fromJson != null)
			{
				return fromJson;
			}
		}
		ScriptTypeInfo value = null;
		if (s_clientProxies.TryGetValue(scriptType, out value))
		{
			if (value.ValueObject)
			{
				return Activator.CreateInstance(value.Type) as IFromJson;
			}
			return Activator.CreateInstance(value.Type, context, null) as IFromJson;
		}
		return null;
	}

	public static IFromJson CreateObjectFromFallbackScriptType(Type fallbackType, ClientRuntimeContext context)
	{
		EnsureInited();
		ScriptTypeInfo value = null;
		if (s_typeToScriptTypeMap.TryGetValue(fallbackType, out value))
		{
			if (value.ValueObject)
			{
				return Activator.CreateInstance(fallbackType) as IFromJson;
			}
			return Activator.CreateInstance(fallbackType, context, null) as IFromJson;
		}
		return null;
	}
}

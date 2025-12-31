using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Threading.Tasks;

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

	private static void EnsureInited()
	{
		if (!s_inited)
		{
			Task task = EnsureInitedAsync();
			task.Wait();
		}
	}

	internal static async Task EnsureInitedAsync()
	{
		if (!s_inited)
		{
			await InitAsync().ConfigureAwait(continueOnCapturedContext: false);
			s_inited = true;
		}
	}

	private static async Task InitAsync()
	{
		PlatformService.CheckPlatformServiceLibrary();
		foreach (Assembly item in await PlatformService.Instance.GetClientTypeAssembliesAsync().ConfigureAwait(continueOnCapturedContext: false))
		{
			try
			{
				if (item.GetCustomAttribute<ClientTypeAssemblyAttribute>() != null)
				{
					AddClientProxyAssembly(item);
				}
			}
			catch (Exception)
			{
			}
		}
	}

	internal static void AddClientProxyAssembly(Assembly assembly)
	{
		ClientTypeAssemblyAttribute customAttribute = assembly.GetCustomAttribute<ClientTypeAssemblyAttribute>();
		if (customAttribute == null)
		{
			return;
		}
		lock (s_lock)
		{
			if (s_loadedAssemblies.ContainsKey(assembly.FullName))
			{
				return;
			}
			foreach (TypeInfo definedType in assembly.DefinedTypes)
			{
				if (!definedType.IsClass)
				{
					continue;
				}
				IEnumerable<ScriptTypeAttribute> customAttributes = definedType.GetCustomAttributes<ScriptTypeAttribute>();
				ScriptTypeAttribute scriptTypeAttribute = null;
				if (customAttributes != null)
				{
					scriptTypeAttribute = customAttributes.FirstOrDefault();
				}
				if (scriptTypeAttribute != null && !string.IsNullOrEmpty(scriptTypeAttribute.ScriptType) && ClientUtility.IsAssignableFrom(typeof(IFromJson), definedType.AsType()))
				{
					ScriptTypeInfo value = new ScriptTypeInfo(definedType.AsType(), scriptTypeAttribute.ValueObject);
					s_clientProxies[scriptTypeAttribute.ScriptType] = value;
					if (!string.IsNullOrEmpty(scriptTypeAttribute.TypeAlias))
					{
						s_clientProxies[scriptTypeAttribute.TypeAlias] = value;
					}
					s_typeToScriptTypeMap[definedType.AsType()] = value;
				}
			}
			if ((object)customAttribute.ScriptTypeFactory != null && Activator.CreateInstance(customAttribute.ScriptTypeFactory) is IScriptTypeFactory item)
			{
				s_scriptTypeFactories.Add(item);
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

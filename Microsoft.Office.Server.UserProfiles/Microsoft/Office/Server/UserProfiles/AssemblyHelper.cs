using System;
using System.Collections.Generic;
using System.Reflection;

namespace Microsoft.Office.Server.UserProfiles;

internal static class AssemblyHelper
{
	internal static IEnumerable<Type> GetDerivedTypes<T>()
	{
		Assembly assembly = Assembly.GetExecutingAssembly();
		try
		{
			Type[] types = assembly.GetTypes();
			foreach (Type tpClass in types)
			{
				if (tpClass.IsSubclassOf(typeof(T)) && !tpClass.IsAbstract)
				{
					yield return tpClass;
				}
			}
		}
		finally
		{
		}
	}

	internal static IEnumerable<Type> GetDerivedTypes<T>(string assemblyName)
	{
		if (string.IsNullOrWhiteSpace(assemblyName))
		{
			throw new ArgumentNullException("assemblyName");
		}
		Assembly assembly = Assembly.Load(assemblyName);
		try
		{
			Type[] types = assembly.GetTypes();
			foreach (Type tpClass in types)
			{
				if (tpClass.IsSubclassOf(typeof(T)) && !tpClass.IsAbstract)
				{
					yield return tpClass;
				}
			}
		}
		finally
		{
		}
	}
}

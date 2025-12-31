using System;
using System.CodeDom;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using System.Web.Compilation;
using System.Web.UI;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Search;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPSatelliteResourceExpressionBuilder : ResourceExpressionBuilder
{
	private static object resourceManagersLock;

	private static Dictionary<string, SPResourceManager> resourceManagers;

	private static CodeMethodReferenceExpression SPResourceRetrievalMethod => new CodeMethodReferenceExpression(new CodeTypeReferenceExpression(typeof(SPSatelliteResourceExpressionBuilder)), "GetLocalizedString");

	private static CodeMethodReferenceExpression ResourceRetrievalMethod => new CodeMethodReferenceExpression(new CodeTypeReferenceExpression(typeof(SPSatelliteResourceExpressionBuilder)), "GetResource");

	private static object ResourceManagersLock
	{
		get
		{
			if (resourceManagersLock == null)
			{
				Interlocked.CompareExchange<object>(ref resourceManagersLock, new object(), (object)null);
			}
			return resourceManagersLock;
		}
	}

	private static Dictionary<string, SPResourceManager> ResourceManagers
	{
		get
		{
			if (resourceManagers == null)
			{
				lock (ResourceManagersLock)
				{
					if (resourceManagers == null)
					{
						resourceManagers = new Dictionary<string, SPResourceManager>(StringComparer.OrdinalIgnoreCase);
					}
				}
			}
			return resourceManagers;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override object ParseExpression(string expression, Type propertyType, ExpressionBuilderContext context)
	{
		if (SearchAdminUtils.GetKeys(expression) != null)
		{
			return null;
		}
		try
		{
			return base.ParseExpression(expression, propertyType, context);
		}
		catch (HttpException)
		{
			if (GetLocalizedString(expression) != null)
			{
				return null;
			}
			throw;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override CodeExpression GetCodeExpression(BoundPropertyEntry entry, object parsedData, ExpressionBuilderContext context)
	{
		CodeExpression codeExpression = null;
		if (entry != null)
		{
			string[] keys = SearchAdminUtils.GetKeys(entry.Expression);
			if (keys != null)
			{
				string value = keys[0];
				string value2 = keys[1];
				codeExpression = new CodeCastExpression(typeof(string), new CodeMethodInvokeExpression(ResourceRetrievalMethod, new CodePrimitiveExpression(value), new CodePrimitiveExpression(value2)));
			}
		}
		try
		{
			if (codeExpression == null)
			{
				codeExpression = base.GetCodeExpression(entry, parsedData, context);
			}
		}
		catch (NullReferenceException)
		{
			if (codeExpression == null && entry != null && GetLocalizedString(entry.Expression) != null)
			{
				return new CodeCastExpression(typeof(string), new CodeMethodInvokeExpression(SPResourceRetrievalMethod, new CodePrimitiveExpression(entry.Expression)));
			}
			throw;
		}
		return codeExpression;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public static string GetLocalizedString(string source)
	{
		string localizedString = SPUtility.GetLocalizedString("$Resources:" + source, "core", (uint)CultureInfo.CurrentUICulture.LCID);
		if (localizedString.StartsWith("$Resources:", StringComparison.InvariantCultureIgnoreCase))
		{
			return null;
		}
		return localizedString;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override object EvaluateExpression(object target, BoundPropertyEntry entry, object parsedData, ExpressionBuilderContext context)
	{
		if (entry == null)
		{
			return base.EvaluateExpression(target, entry, parsedData, context);
		}
		string[] keys = SearchAdminUtils.GetKeys(entry.Expression);
		if (keys != null)
		{
			string classKey = keys[0];
			string resourceKey = keys[1];
			return GetResource(classKey, resourceKey);
		}
		if (entry.PropertyInfo != null)
		{
			try
			{
				return base.EvaluateExpression(target, entry, parsedData, context);
			}
			catch (NullReferenceException)
			{
				string localizedString = GetLocalizedString(entry.Expression);
				if (localizedString == null)
				{
					throw;
				}
				return localizedString;
			}
		}
		if (!(parsedData is ResourceExpressionFields resourceExpressionFields))
		{
			return null;
		}
		object obj = null;
		obj = ((resourceExpressionFields.ClassKey != null && resourceExpressionFields.ClassKey.Trim().Length != 0) ? HttpContext.GetGlobalResourceObject(resourceExpressionFields.ClassKey, resourceExpressionFields.ResourceKey, null) : HttpContext.GetLocalResourceObject(context.VirtualPath, resourceExpressionFields.ResourceKey, null));
		if (obj == null)
		{
			string localizedString2 = GetLocalizedString(entry.Expression);
			if (localizedString2 != null)
			{
				return localizedString2;
			}
		}
		return obj;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public static string GetResource(string classKey, string resourceKey)
	{
		if (string.IsNullOrEmpty(classKey) || string.IsNullOrEmpty(resourceKey))
		{
			return string.Empty;
		}
		classKey = classKey.Trim();
		resourceKey = resourceKey.Trim();
		if (classKey.Length == 0 || resourceKey.Length == 0)
		{
			return string.Empty;
		}
		SPResourceManager value = null;
		if (!ResourceManagers.TryGetValue(classKey, out value))
		{
			lock (ResourceManagersLock)
			{
				if (!ResourceManagers.TryGetValue(classKey, out value))
				{
					value = GetNewResourceManager(classKey);
					ResourceManagers[classKey] = value;
				}
			}
		}
		if (value != null)
		{
			return value.GetString(resourceKey);
		}
		object globalResourceObject = HttpContext.GetGlobalResourceObject(classKey, resourceKey, null);
		return (string)globalResourceObject;
	}

	private static SPResourceManager GetNewResourceManager(string codeAssemblyName)
	{
		Assembly assembly = typeof(SPSatelliteResourceExpressionBuilder).Assembly;
		AssemblyName assemblyName = null;
		FileIOPermission fileIOPermission = new FileIOPermission(PermissionState.None);
		fileIOPermission.AllLocalFiles = FileIOPermissionAccess.PathDiscovery;
		fileIOPermission.Assert();
		try
		{
			assemblyName = assembly.GetName();
		}
		finally
		{
			CodeAccessPermission.RevertAssert();
		}
		AssemblyName assemblyName2 = new AssemblyName();
		assemblyName2.Name = codeAssemblyName + ".Intl";
		assemblyName2.Version = assemblyName.Version;
		assemblyName2.SetPublicKey(assemblyName.GetPublicKey());
		assemblyName2.CultureInfo = CultureInfo.InvariantCulture;
		Assembly assembly2 = null;
		try
		{
			assembly2 = Assembly.Load(assemblyName2);
		}
		catch (FileNotFoundException)
		{
			return null;
		}
		catch (FileLoadException)
		{
			return null;
		}
		catch (BadImageFormatException)
		{
			return null;
		}
		return new SPResourceManager(codeAssemblyName, assembly2);
	}

	public SPSatelliteResourceExpressionBuilder()
	{
	}
}

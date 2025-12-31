using System;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class MethodRuntime
{
	private static MethodRuntime instance;

	private static object sync = new object();

	public static MethodRuntime Instance
	{
		get
		{
			if (instance == null)
			{
				lock (sync)
				{
					if (instance == null)
					{
						instance = new MethodRuntime();
					}
				}
			}
			return instance;
		}
	}

	protected MethodRuntime()
	{
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	public IFilterCollection GetFilters(IMethod thisMethod, IMethodInstance methodInstance)
	{
		IFilterDescriptorCollection filterDescriptors = thisMethod.GetFilterDescriptors();
		FilterCollection filterCollection = new FilterCollection();
		foreach (IFilterDescriptor item in filterDescriptors)
		{
			if (!item.FilterType.IsSubclassOf(typeof(UserInputFilter)) && item.Type != FilterType.InputOutput && item.Type != FilterType.Output && item.Type != FilterType.Batching && item.Type != FilterType.BatchingTermination)
			{
				continue;
			}
			FilterBase filterBase = null;
			try
			{
				filterBase = (FilterBase)Activator.CreateInstance(item.FilterType, item, methodInstance);
			}
			catch (TargetInvocationException ex)
			{
				if (PortalLog.ShouldLog(PortalLogLevel.Critical, ULSCat.msoulscat_SPS_BusinessData))
				{
					PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, "Error while instantiating Filter Type: " + item.FilterType.AssemblyQualifiedName);
					Exception ex2 = ex;
					int num = 1;
					while (ex2 != null)
					{
						PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, "Inner exception " + num + ": ");
						PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, ex2.ToString());
						ex2 = ex2.InnerException;
						num++;
					}
				}
				throw ex.InnerException;
			}
			filterCollection.Add(filterBase);
		}
		return filterCollection;
	}

	public object[] CreateDefaultParameterInstances(IMethod thisMethod, IMethodInstance forMethodInstance)
	{
		if (forMethodInstance == null)
		{
			throw new ArgumentNullException("forMethodInstance");
		}
		object[] array = null;
		if (forMethodInstance.GetMethod().Id == thisMethod.Id)
		{
			IMethodInternal methodInternal = thisMethod as IMethodInternal;
			IParameterCollection parameters = thisMethod.GetParameters();
			return methodInternal.CreateDefaultParameterInstancesInternal(forMethodInstance, parameters);
		}
		throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Method_cs0"), "forMethodInstance");
	}

	public object[] CreateDefaultParameterInstancesInternal(IMethod thisMethod, IMethodInstance forMethodInstance, IParameterCollection parameters)
	{
		parameters = thisMethod.GetParameters();
		object[] array = new object[parameters.Count];
		int num = 0;
		IParameter metadataObject = null;
		foreach (IParameter parameter in parameters)
		{
			if (parameter.Direction == DirectionType.Out || parameter.Direction == DirectionType.Return)
			{
				array[parameter.OrdinalNumber] = null;
			}
			else
			{
				IParameterInternal parameterInternal = parameter as IParameterInternal;
				array[parameter.OrdinalNumber] = parameterInternal.CreateDefaultInstanceInternal(forMethodInstance);
			}
			if (parameter.Direction == DirectionType.Return)
			{
				num++;
				metadataObject = parameter;
			}
		}
		if (num > 1)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Parameter_MultipleReturnParameters_AtRuntime"), new object[3]
			{
				thisMethod.Name,
				thisMethod.GetDataClass().Name,
				thisMethod.GetDataClass().Namespace
			}), metadataObject, "DirectionType", ExceptionHelper.Instance);
		}
		return array;
	}

	public IParameterCollection GetNonReturnParameters(IMethod @this)
	{
		ParameterCollection parameterCollection = new ParameterCollection();
		foreach (IParameter parameter in @this.GetParameters())
		{
			if (parameter.Direction != DirectionType.Return && parameter.Direction != DirectionType.Out)
			{
				parameterCollection.Add(parameter);
			}
		}
		return parameterCollection;
	}
}

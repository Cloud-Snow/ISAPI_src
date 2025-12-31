using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.SystemSpecific.Db;
using Microsoft.SharePoint.BusinessData.SystemSpecific.WebService;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class RemoterRuntime
{
	private static RemoterRuntime instance;

	private static object syncRoot = new object();

	private static HybridDictionary proxyCache;

	public static RemoterRuntime Instance
	{
		get
		{
			if (instance == null)
			{
				lock (syncRoot)
				{
					if (instance == null)
					{
						instance = new RemoterRuntime();
						proxyCache = new HybridDictionary();
					}
				}
			}
			return instance;
		}
	}

	public object RemoteCall(IDataClass thisDataClass, ILobSystemInstance lobSystemInstance, IMethodInstance methodInstanceToExecute, ref object[] overrideArgs)
	{
		string address = lobSystemInstance.GetProperties()["Remoter Address"] as string;
		IRemoteExecutionService proxyFor = GetProxyFor(address);
		string[] array = new string[overrideArgs.Length];
		IParameterCollection parameters = methodInstanceToExecute.GetMethod().GetParameters();
		foreach (IParameter item in parameters)
		{
			int ordinalNumber = item.OrdinalNumber;
			object parameterRootValue = RuleInterpretingTypeReflector.GetParameterRootValue(item.GetRootTypeDescriptor(), overrideArgs[ordinalNumber]);
			array[ordinalNumber] = FieldValueHelpers.Serialize(item.GetRootTypeDescriptor(), parameterRootValue);
		}
		Stream stream = proxyFor.ExecuteBdcMethod(thisDataClass.Namespace, thisDataClass.Name, thisDataClass.Version.ToString(), lobSystemInstance.Name, methodInstanceToExecute.Name, CultureInfo.CurrentCulture.LCID, array);
		IDataStreamClient dataStreamClient = null;
		dataStreamClient = ((lobSystemInstance.GetLobSystem().SystemType != SystemType.Database) ? ((IDataStreamClient)new WebServiceDataStreamClient()) : ((IDataStreamClient)new DbDataStreamClient()));
		dataStreamClient.SetStream(stream);
		IParameterCollection parameterCollection = AdjustParameters(methodInstanceToExecute, methodInstanceToExecute.GetMethod());
		object[] streamData = dataStreamClient.GetStreamData(parameterCollection);
		int num = 0;
		object result = null;
		foreach (IParameter item2 in parameterCollection)
		{
			if (item2.Direction == DirectionType.Return)
			{
				result = streamData[num];
			}
			overrideArgs[item2.OrdinalNumber] = streamData[num++];
		}
		return result;
	}

	public bool ShouldGoThroughRemoter(ILobSystemInstance lsi)
	{
		if (lsi.GetProperties().TryGetValue("Remoter Address", out var _))
		{
			string value2 = lsi.GetProperties()["Remoter Address"] as string;
			if (!string.IsNullOrEmpty(value2))
			{
				return true;
			}
		}
		return false;
	}

	private IRemoteExecutionService GetProxyFor(string address)
	{
		object obj = null;
		if (proxyCache.Contains(address))
		{
			obj = proxyCache[address];
		}
		else
		{
			obj = new RemoterProxy(address);
			proxyCache.Add(address, obj);
		}
		return (IRemoteExecutionService)obj;
	}

	internal static IParameterCollection AdjustParameters(IMethodInstance methodInstance, IMethod method)
	{
		ParameterCollection parameterCollection = new ParameterCollection();
		IParameterCollection parameters = method.GetParameters();
		IParameter parameter = null;
		if (methodInstance.GetProperties().TryGetValue("StreamParameter", out var value))
		{
			string text = value as string;
			foreach (IParameter item in parameters)
			{
				if (item.Name == text)
				{
					parameter = item;
				}
				else if (item.Direction != DirectionType.In)
				{
					parameterCollection.Add(item);
				}
			}
		}
		else
		{
			if (methodInstance.HasReturnTypeDescriptor)
			{
				parameter = methodInstance.GetReturnTypeDescriptor().GetParameter();
			}
			foreach (IParameter item2 in parameters)
			{
				bool flag = true;
				if (parameter != null && item2.Id == parameter.Id)
				{
					flag = false;
				}
				if (flag && item2.Direction != DirectionType.In)
				{
					parameterCollection.Add(item2);
				}
			}
		}
		if (parameter != null)
		{
			parameterCollection.Add(parameter);
		}
		return parameterCollection;
	}
}

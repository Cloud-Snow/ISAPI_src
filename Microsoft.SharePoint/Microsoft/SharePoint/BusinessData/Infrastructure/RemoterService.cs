using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.ServiceModel;
using System.ServiceModel.Activation;
using System.Threading;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.BusinessData.SystemSpecific.Db;
using Microsoft.SharePoint.BusinessData.SystemSpecific.WebService;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Infrastructure;

[AspNetCompatibilityRequirements(RequirementsMode = AspNetCompatibilityRequirementsMode.Allowed)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class RemoterService : IRemoteExecutionService
{
	private IMetadataCatalog GetCatalog()
	{
		IMetadataCatalog result = null;
		BdcService value = SPFarm.Local.Services.GetValue<BdcService>(string.Empty);
		if (null != value)
		{
			result = value.GetDatabaseBackedMetadataCatalog(SPServiceContext.Current);
		}
		return result;
	}

	public Stream ExecuteBdcMethod(string dataClassNamespace, string dataClassName, string dataClassVersion, string lobSystemInstanceName, string methodInstanceName, int callerLcid, string[] serializedOverrideArgs)
	{
		if (dataClassNamespace == null)
		{
			throw new ArgumentNullException("dataClassNamespace");
		}
		if (dataClassName == null)
		{
			throw new ArgumentNullException("dataClassName");
		}
		if (dataClassVersion == null)
		{
			throw new ArgumentNullException("dataClassVersion");
		}
		if (lobSystemInstanceName == null)
		{
			throw new ArgumentNullException("lobSystemInstanceName");
		}
		if (methodInstanceName == null)
		{
			throw new ArgumentNullException("methodInstanceName");
		}
		if (serializedOverrideArgs == null)
		{
			throw new ArgumentNullException("serializedOverrideArgs");
		}
		CultureInfo currentCulture = CultureInfo.CurrentCulture;
		Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(callerLcid);
		try
		{
			IMetadataCatalog catalog = GetCatalog();
			IDataClass entity = catalog.GetEntity(dataClassNamespace, dataClassName);
			if (entity.Version.ToString() != dataClassVersion)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, "ApplicationRegistry_Remoter_VersionMismatch", new object[2]
				{
					dataClassVersion,
					entity.Version.ToString()
				}));
			}
			ILobSystem lobSystem = entity.GetLobSystem();
			ILobSystemInstance lobSystemInstance = lobSystem.GetLobSystemInstances()[lobSystemInstanceName];
			IMethodInstance methodInstance = entity.GetMethodInstances()[methodInstanceName];
			IMethod method = methodInstance.GetMethod();
			object[] overrideArgs = new object[serializedOverrideArgs.Length];
			IParameterCollection parameters = method.GetParameters();
			foreach (IParameter item in parameters)
			{
				int ordinalNumber = item.OrdinalNumber;
				object processedValue = FieldValueHelpers.Deserialize(item.GetRootTypeDescriptor(), serializedOverrideArgs[ordinalNumber], null);
				overrideArgs[ordinalNumber] = RuleInterpretingTypeReflector.SetParameterRootValue(item.GetRootTypeDescriptor(), processedValue);
			}
			object obj = DataClassRuntime.Instance.ExecuteInternal(entity, lobSystemInstance, lobSystem, methodInstance, method, MethodRuntime.Instance.GetNonReturnParameters(method), ref overrideArgs);
			DataStreamServer dataStreamServer = null;
			dataStreamServer = ((lobSystem.SystemType != SystemType.Database) ? ((DataStreamServer)new WebServiceDataStreamServer()) : ((DataStreamServer)new DbDataStreamServer()));
			IParameterCollection parameterCollection = RemoterRuntime.AdjustParameters(methodInstance, method);
			object[] array = new object[parameterCollection.Count];
			int num = 0;
			foreach (IParameter item2 in parameterCollection)
			{
				if (item2.Direction != DirectionType.Return)
				{
					array[num++] = overrideArgs[item2.OrdinalNumber];
				}
				else
				{
					array[num++] = obj;
				}
			}
			dataStreamServer.SetStreamData(array, parameterCollection);
			return dataStreamServer;
		}
		catch (BdcException ex)
		{
			ex.ServerStackTrace = ex.StackTrace;
			throw new FaultException<BdcSerializedExceptionState>(BdcSerializedExceptionState.GetState(ex));
		}
		catch (ArgumentNullException detail)
		{
			throw new FaultException<ArgumentNullException>(detail);
		}
		catch (ArgumentOutOfRangeException detail2)
		{
			throw new FaultException<ArgumentOutOfRangeException>(detail2);
		}
		catch (ArgumentException ex2)
		{
			if (ex2.InnerException != null)
			{
				ex2 = new ArgumentException(ex2.Message, ex2.ParamName);
			}
			throw new FaultException<ArgumentException>(ex2);
		}
		catch (InvalidOperationException detail3)
		{
			throw new FaultException<InvalidOperationException>(detail3);
		}
		catch (Exception ex3)
		{
			BdcException ex4 = new BdcException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_BdcServiceApplication_UnknownException"), new object[1] { ex3.ToString() }), ex3);
			ex4.ServerStackTrace = ex3.StackTrace;
			throw new FaultException<BdcSerializedExceptionState>(BdcSerializedExceptionState.GetState(ex4));
		}
		finally
		{
			Thread.CurrentThread.CurrentCulture = currentCulture;
		}
	}
}

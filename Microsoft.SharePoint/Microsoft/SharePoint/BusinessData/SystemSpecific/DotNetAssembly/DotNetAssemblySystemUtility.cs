using System;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using System.Threading;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.BusinessData.SystemSpecific;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.DotNetAssembly;

internal class DotNetAssemblySystemUtility : AbstractSystemUtility, ISystemProxyAssemblyManager
{
	private const int LockTimeout = 300000;

	private static Dictionary<string, bool> GacedEntityTypesCache = new Dictionary<string, bool>(64);

	private static readonly ReaderWriterLock rwLock = new ReaderWriterLock();

	public override void ExecuteStatic(IMethodInstance methodInstance, ILobSystemInstance lobSystemInstance, object[] args, IExecutionContext context)
	{
		if (methodInstance == null)
		{
			throw new ArgumentNullException("methodInstance");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		LobSystemInstanceRuntime.EnsureBdcIsUnPartitioned(lobSystemInstance);
		IEntity entity = methodInstance.GetMethod().GetDataClass() as IEntity;
		INamedPropertyDictionary properties = entity.GetProperties();
		if (properties == null || !properties.ContainsKey("Class"))
		{
			ULS.SendTraceTag(963998009u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Entity {0} does not contain {1} property.", entity.Name, "Class");
			throw new MissingMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DotNetAssemblySystemUtility_cs1"), new object[3]
			{
				entity.Name,
				"Class",
				SystemType.DotNetAssembly.ToString()
			}));
		}
		bool flag = true;
		object connection = null;
		object obj = null;
		DotNetAssemblyConnectionManager dotNetAssemblyConnectionManager = Initialize(lobSystemInstance);
		if (lobSystemInstance.CurrentConnection == null && !IsEntityClassTypeInGac(properties["Class"].ToString()))
		{
			ULS.SendTraceTag(963998049u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "CurrentConnection is null, getting the connection from connection manager.");
			connection = dotNetAssemblyConnectionManager.GetConnection();
			ULS.SendTraceTag(963998050u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Got the connection, managing connection in the system utility.");
			flag = false;
		}
		try
		{
			ULS.SendTraceTag(963998051u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Getting the entity class instance from connection manager.");
			obj = dotNetAssemblyConnectionManager.GetEntityObject(entity);
			if (obj is IContextProperty contextProperty)
			{
				ULS.SendTraceTag(963998052u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Entity class instance inherits from IContextProperty, will set the properties for IContextProperty.");
				contextProperty.MethodInstance = methodInstance;
				contextProperty.LobSystemInstance = lobSystemInstance;
				contextProperty.ExecutionContext = context;
			}
			Execute(new object[3] { obj, methodInstance, args });
		}
		finally
		{
			if (!flag)
			{
				ULS.SendTraceTag(963998053u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Closing the connection, managing connection in the system utility.");
				dotNetAssemblyConnectionManager.CloseConnection(connection);
			}
		}
	}

	public object Execute(object[] args)
	{
		object obj = args[0];
		IMethodInstance methodInstance = (IMethodInstance)args[1];
		object[] array = (object[])args[2];
		IMethod method = methodInstance.GetMethod();
		string text = ((method.LobName != null) ? method.LobName : method.Name);
		IParameterCollection parameters = methodInstance.GetMethod().GetParameters();
		MethodInfo methodInfo = null;
		object[] methodArgs = null;
		methodInfo = FindMethodInfo(obj, methodInstance, text, array, BindingFlags.Instance | BindingFlags.Public, out methodArgs);
		if (methodInfo == null)
		{
			methodInfo = FindMethodInfo(obj, methodInstance, text, array, BindingFlags.Static | BindingFlags.Public, out methodArgs);
		}
		if (methodInfo == null)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DotNetAssemblySystemUtility_cs3"), new object[1] { text }), methodInstance.GetMethod(), "Name", ExceptionHelper.Instance);
		}
		object obj2 = null;
		try
		{
			ULS.SendTraceTag(963998054u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Parameter Signature: {0}", DumpSignature(methodInstance.GetMethod()));
			ULS.SendTraceTag(963998055u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Parameter Values: ");
			string[] array2 = DumpParameters(methodInstance.GetMethod(), methodArgs).Split(new char[1] { '\n' }, StringSplitOptions.RemoveEmptyEntries);
			string[] array3 = array2;
			foreach (string output in array3)
			{
				ULS.SendTraceTag(963998056u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, output);
			}
			obj2 = methodInfo.Invoke(obj, methodArgs);
		}
		catch (TargetInvocationException ex)
		{
			ULS.SendTraceTag(963998057u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Error while executing method.");
			Exception ex2 = ex;
			if (ex.InnerException != null)
			{
				Exception ex3 = ex;
				int num = 1;
				while (ex3 != null)
				{
					ULS.SendTraceTag(963998058u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Inner exception {0}: {1}", num, ex3.ToString());
					ex3 = ex3.InnerException;
					num++;
				}
				ex2 = ex.InnerException;
			}
			if (ex2 is BdcException)
			{
				throw ex2;
			}
			throw new RuntimeException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DotNetAssemblySystemUtility_cs4"), methodInstance.Name, methodInstance.GetMethod().GetDataClass().Name, methodInstance.GetMethod().GetDataClass().Namespace, text, obj, ex2.Message), ex2);
		}
		int num2 = 0;
		foreach (IParameter item in parameters)
		{
			switch (item.Direction)
			{
			case DirectionType.In:
			case DirectionType.Out:
			case DirectionType.InOut:
				array[item.OrdinalNumber] = methodArgs[num2++];
				break;
			case DirectionType.Return:
				array[item.OrdinalNumber] = obj2;
				break;
			}
		}
		return null;
	}

	protected virtual DotNetAssemblyConnectionManager Initialize(ILobSystemInstance lobSystemInstance)
	{
		ULS.SendTraceTag(1702113384u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Initialize method called for DotNetAssemblySystemUtility");
		DotNetAssemblyConnectionManager dotNetAssemblyConnectionManager = null;
		return (DotNetAssemblyConnectionManager)ConnectionManagerFactory.Value.GetConnectionManager(lobSystemInstance);
	}

	private static bool IsEntityClassTypeInGac(string entityTypeName)
	{
		ULS.SendTraceTag(1702113385u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Determining if the type '{0}' is in the GAC.", entityTypeName);
		rwLock.AcquireReaderLock(300000);
		bool flag = false;
		try
		{
			if (!GacedEntityTypesCache.ContainsKey(entityTypeName))
			{
				LockCookie lockCookie = rwLock.UpgradeToWriterLock(300000);
				try
				{
					Type type = Type.GetType(entityTypeName);
					if (type != null)
					{
						flag = true;
					}
					GacedEntityTypesCache[entityTypeName] = flag;
				}
				finally
				{
					rwLock.DowngradeFromWriterLock(ref lockCookie);
				}
			}
		}
		finally
		{
			rwLock.ReleaseReaderLock();
		}
		ULS.SendTraceTag(1702113386u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Is type '{0}' in the GAC : {1}", entityTypeName, flag);
		return flag;
	}

	private MethodInfo FindMethodInfo(object entityClass, IMethodInstance methodInstance, string methodName, object[] methodSignatureArgs, BindingFlags bindingFlags, out object[] methodArgs)
	{
		methodArgs = null;
		MethodInfo methodInfo = null;
		MemberInfo[] member = entityClass.GetType().GetMember(methodName, bindingFlags);
		IList<Type> list = new List<Type>();
		IList<object> list2 = new List<object>(methodSignatureArgs.Length);
		IParameterCollection parameters = methodInstance.GetMethod().GetParameters();
		int num = 0;
		foreach (IParameter item in parameters)
		{
			if (item.Direction != DirectionType.Return)
			{
				list2.Add(methodSignatureArgs[num]);
				if (member.Length > 1)
				{
					Type type = item.TypeReflector.ResolveDotNetType(item.GetRootTypeDescriptor().TypeName, item.GetMethod().GetDataClass().GetLobSystem());
					if (item.Direction == DirectionType.Out || item.Direction == DirectionType.InOut)
					{
						list.Add(type.MakeByRefType());
					}
					else
					{
						list.Add(type);
					}
				}
			}
			num++;
		}
		methodArgs = new object[list2.Count];
		list2.CopyTo(methodArgs, 0);
		if (member.Length > 1)
		{
			Type[] array = new Type[list.Count];
			list.CopyTo(array, 0);
			try
			{
				return entityClass.GetType().GetMethod(methodName, bindingFlags, null, array, null);
			}
			catch (AmbiguousMatchException inner)
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DotNetAssemblySystemUtility_cs2"), new object[1] { methodName }), inner, methodInstance.GetMethod(), "Name", ExceptionHelper.Instance);
			}
		}
		if (member.Length == 1)
		{
			return member[0] as MethodInfo;
		}
		return null;
	}

	public byte[] RetreiveAssemblyBytes(byte[] storedBytes, out IList<byte[]> dependentAssemblies)
	{
		if (storedBytes == null)
		{
			throw new ArgumentNullException("storedBytes");
		}
		return CompositeByteArray.Unpack(storedBytes, out dependentAssemblies);
	}

	internal override string GetLobServerName(ILobSystemInstance lobSystemInstance)
	{
		throw new NotImplementedException();
	}
}

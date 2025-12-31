using System;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class DataClassRuntime
{
	private static DataClassRuntime instance;

	private static object sync = new object();

	private static object systemUtilitySync = new object();

	private static ISystemUtility nullSystemUtility = new NullSystemUtility();

	private static IDictionary<Type, ISystemUtility> instantiatedShims;

	public static DataClassRuntime Instance
	{
		get
		{
			if (instance == null)
			{
				lock (sync)
				{
					if (instance == null)
					{
						instance = new DataClassRuntime();
					}
				}
			}
			return instance;
		}
	}

	protected DataClassRuntime()
	{
	}

	internal ISystemUtility GetSystemUtility(ILobSystem lobsystem)
	{
		ISystemUtility value;
		if (instantiatedShims == null)
		{
			lock (systemUtilitySync)
			{
				if (instantiatedShims == null)
				{
					instantiatedShims = new Dictionary<Type, ISystemUtility>();
					value = CreateSystemUtility(lobsystem);
					instantiatedShims[lobsystem.SystemUtilityType] = value;
					return value;
				}
			}
		}
		instantiatedShims.TryGetValue(lobsystem.SystemUtilityType, out value);
		if (value == null || value == nullSystemUtility)
		{
			lock (systemUtilitySync)
			{
				instantiatedShims.TryGetValue(lobsystem.SystemUtilityType, out value);
				if (value == null || value == nullSystemUtility)
				{
					value = CreateSystemUtility(lobsystem);
					instantiatedShims[lobsystem.SystemUtilityType] = value;
				}
			}
		}
		return value;
	}

	private void RemoveSystemUtility(ILobSystem lobsystem)
	{
		lock (systemUtilitySync)
		{
			ISystemUtility systemUtility = instantiatedShims[lobsystem.SystemUtilityType];
			if (systemUtility is IDisposable disposable)
			{
				try
				{
					disposable.Dispose();
				}
				catch
				{
				}
			}
			instantiatedShims[lobsystem.SystemUtilityType] = nullSystemUtility;
		}
	}

	public virtual object Execute(IDataClass thisDataClass, IMethodInstance methodInstanceToExecute, ILobSystemInstance lobSystemInstance)
	{
		if (methodInstanceToExecute == null)
		{
			throw new ArgumentNullException("methodInstanceToExecute");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		ILobSystem lobSystem = lobSystemInstance.GetLobSystem();
		if (lobSystem.Id != thisDataClass.GetLobSystem().Id)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs0"), "lobSystemInstance");
		}
		IMethod method = methodInstanceToExecute.GetMethod();
		if (method.GetDataClass().Id != thisDataClass.Id)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs1"), "methodInstanceToExecute");
		}
		IMethodInternal methodInternal = method as IMethodInternal;
		IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
		object[] overrideArgs = methodInternal.CreateDefaultParameterInstancesInternal(methodInstanceToExecute, nonReturnParameters);
		return ExecuteInternal(thisDataClass, lobSystemInstance, lobSystemInstance.GetLobSystem(), methodInstanceToExecute, method, nonReturnParameters, ref overrideArgs);
	}

	public virtual object Execute(IDataClass thisDataClass, IMethodInstance methodInstanceToExecute, ILobSystemInstance lobSystemInstance, ref object[] overrideArgs)
	{
		if (methodInstanceToExecute == null)
		{
			throw new ArgumentNullException("methodInstanceToExecute");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (overrideArgs == null)
		{
			throw new ArgumentNullException("overrideArgs");
		}
		ILobSystem lobSystem = lobSystemInstance.GetLobSystem();
		if (lobSystem.Id != thisDataClass.GetLobSystem().Id)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs0"), "lobSystemInstance");
		}
		IMethod method = methodInstanceToExecute.GetMethod();
		if (method.GetDataClass().Id != thisDataClass.Id)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs1"), "methodInstanceToExecute");
		}
		IMethodInternal methodInternal = method as IMethodInternal;
		IParameterCollection parameters = methodInternal.GetParameters();
		if (overrideArgs.Length != parameters.Count)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs2"), "overrideArgs");
		}
		IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
		return ExecuteInternal(thisDataClass, lobSystemInstance, lobSystem, methodInstanceToExecute, method, nonReturnParameters, ref overrideArgs);
	}

	internal virtual object ExecuteInternal(IDataClass thisDataClass, ILobSystemInstance lobSystemInstance, ILobSystem lobSystem, IMethodInstance methodInstanceToExecute, IMethod methodToExecute, IParameterCollection nonReturnParameters, ref object[] overrideArgs)
	{
		MethodExecutionInfo methodExecutionInfo = null;
		ISystemUtility systemUtility = GetSystemUtility(lobSystem);
		string text = null;
		if (SPFarm.Local.Properties["DisableIntranetCallsInBCS"] as bool? == true)
		{
			bool flag = true;
			if (systemUtility is AbstractSystemUtility abstractSystemUtility)
			{
				text = abstractSystemUtility.GetLobServerName(lobSystemInstance);
				if (CommonUtility.IsIntranetAddress(text))
				{
					ULS.SendTraceTag(843875u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Intranet calls are not allowed in the Farm level setting. Blocking the intranet calls");
					throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_IntranetCall"));
				}
				ULS.SendTraceTag(843904u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "It's a internet BCS method call. Allowing the server to make the call.");
			}
			else
			{
				if (!IsLobSystemWhiteListed(lobSystem))
				{
					ULS.SendTraceTag(843905u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "3rd party shims don't support intranet calls blocking feature hence blocking the call.");
					throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ThirdPartyIntranetCallError"));
				}
				ULS.SendTraceTag(2421525u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Intranet BCS method call is allowed for lobSystem {0}. Allowing the server to make the call.", lobSystem.Name);
				flag = false;
			}
		}
		CheckIfAppIsAuthorizedToUseConnection(lobSystemInstance);
		try
		{
			LogSqmData(lobSystem, lobSystemInstance, systemUtility);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1953921u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Exception occured while logging Sqm data. Exception message: {0}", ex.Message);
		}
		if (ExecutionContext.Current != null)
		{
			IFilterCollection filters = methodInstanceToExecute.GetFilters();
			foreach (IFilter item in filters)
			{
				if (item is IUserInputFilterInternal userInputFilterInternal)
				{
					userInputFilterInternal.SetFilterValues(overrideArgs);
				}
			}
			methodExecutionInfo = new MethodExecutionInfo(lobSystemInstance, methodInstanceToExecute, overrideArgs, filters, lobSystem.SystemUtilityType);
			ExecutionContext.Current.AddExecutedMethod(methodExecutionInfo);
			ExecutionContext.Current.RaiseMethodExecuting(methodExecutionInfo);
			ApplyFilters(overrideArgs, filters, methodToExecute, nonReturnParameters);
		}
		if (RemoterRuntime.Instance.ShouldGoThroughRemoter(lobSystemInstance))
		{
			return RemoterRuntime.Instance.RemoteCall(thisDataClass, lobSystemInstance, methodInstanceToExecute, ref overrideArgs);
		}
		IAccessControlledMetadataObjectInternal accessControlledMetadataObjectInternal = methodInstanceToExecute as IAccessControlledMetadataObjectInternal;
		IAccessControlList accessControlList = null;
		accessControlList = ((accessControlledMetadataObjectInternal == null) ? methodInstanceToExecute.GetAccessControlList() : accessControlledMetadataObjectInternal.GetAccessControlListInternal());
		if (!accessControlList.AccessCheck(BdcRights.Execute))
		{
			ULS.SendTraceTag(1731226225u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, AccessDeniedException.FormatError(accessControlList, methodInstanceToExecute.GetType(), methodInstanceToExecute.Name));
			throw new AccessDeniedException(methodInstanceToExecute.GetType(), methodInstanceToExecute.Name, ExceptionHelper.Instance);
		}
		IDataClass dataClass = methodToExecute.GetDataClass();
		INamedPropertyDictionary properties = dataClass.GetProperties();
		bool flag2 = true;
		if (properties.ContainsKey("Audit"))
		{
			bool? flag3 = properties["Audit"] as bool?;
			if (flag3.HasValue)
			{
				flag2 = !flag3.Value;
			}
		}
		if (flag2)
		{
			DatabaseBackedMetadataCatalog databaseBackedMetadataCatalog = thisDataClass.Catalog as DatabaseBackedMetadataCatalog;
		}
		try
		{
			bool flag4 = true;
			IExecutionContextInternal current2 = ExecutionContext.Current;
			if (current2 != null)
			{
				flag4 = !current2.PreventNextExecution;
				current2.PreventNextExecution = false;
			}
			if (flag4)
			{
				LogAppCallForAnalytics(lobSystem);
				ExecuteInternalWithAuthNFailureRetry(systemUtility, methodInstanceToExecute, methodToExecute, lobSystemInstance, lobSystem, nonReturnParameters, overrideArgs);
				PerfCounterWrapper.IncrementBdcOnlineStereotypeCounterInstance(methodInstanceToExecute.MethodInstanceType, lobSystemInstance.GetDefaultDisplayName());
			}
		}
		catch (Exception ex2)
		{
			PerfCounterWrapper.IncrementBdcOnlineCounterInstance(BdcOnlinePerfCounter.TotalFailures, lobSystemInstance.GetDefaultDisplayName());
			if (ExecutionContext.Current != null && methodExecutionInfo != null)
			{
				methodExecutionInfo.Exception = ex2;
			}
			if (!typeof(BdcException).IsAssignableFrom(ex2.GetType()))
			{
				RemoveSystemUtility(lobSystem);
				throw new BdcException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ShimExecutionException"), new object[1] { ex2.Message }), ex2, ExceptionHelper.Instance);
			}
			string error = string.Format(CultureInfo.InvariantCulture, "{0} LOBSystem: '{1}' LOBSytemInstance: '{2}' Entity: '{3}'  Method: '{4}'", ex2.Message, lobSystem.GetDefaultDisplayName(), lobSystemInstance.GetDefaultDisplayName(), thisDataClass.GetDefaultDisplayName(), methodToExecute.GetDefaultDisplayName());
			BdcClientUtil.LogBcsErrorToUsageProvider(lobSystem.Catalog, error);
			throw;
		}
		finally
		{
			ClearSensitiveFilters(lobSystemInstance, lobSystem, methodInstanceToExecute, methodToExecute, nonReturnParameters, ref overrideArgs);
		}
		if (flag2)
		{
			DatabaseBackedMetadataCatalog databaseBackedMetadataCatalog2 = thisDataClass.Catalog as DatabaseBackedMetadataCatalog;
		}
		if (ExecutionContext.Current != null)
		{
			SetOutputFilters(methodExecutionInfo.Filters, overrideArgs);
			ExecutionContext.Current.RaiseMethodExecuted(methodExecutionInfo);
			methodExecutionInfo.Parameters = new object[overrideArgs.Length];
			for (int i = 0; i < overrideArgs.Length; i++)
			{
				methodExecutionInfo.Parameters[i] = overrideArgs[i];
			}
		}
		object result = null;
		if (methodInstanceToExecute.HasReturnTypeDescriptor)
		{
			IParameter parameter = methodInstanceToExecute.GetReturnTypeDescriptor().GetParameter();
			IParameterCollection parameters = methodToExecute.GetParameters();
			for (int j = 0; j < parameters.Count; j++)
			{
				IParameter parameter2 = parameters[j];
				if (parameter.Id == parameter2.Id)
				{
					result = overrideArgs[j];
					if (ExecutionContext.Current != null)
					{
						methodExecutionInfo.Parameters[j] = null;
					}
					break;
				}
			}
		}
		return result;
	}

	private static bool IsLobSystemWhiteListed(ILobSystem lobSystem)
	{
		if (lobSystem == null)
		{
			return false;
		}
		string name = lobSystem.Name;
		if (string.IsNullOrWhiteSpace(name))
		{
			return false;
		}
		bool result = false;
		char[] separator = new char[1] { ',' };
		string text = SPFarm.Local.Properties["EnableIntranetCallForLobSystems"] as string;
		string[] array = (string.IsNullOrWhiteSpace(text) ? null : text.Split(separator, StringSplitOptions.RemoveEmptyEntries));
		if (array != null)
		{
			string[] array2 = array;
			foreach (string strA in array2)
			{
				if (string.Compare(strA, name, StringComparison.OrdinalIgnoreCase) == 0)
				{
					result = true;
					break;
				}
			}
			try
			{
				if (!(lobSystem is Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic.LobSystem lobSystem2) || !lobSystem2.SystemUtilityType.Assembly.IsFullyTrusted)
				{
					result = false;
					ULS.SendTraceTag(2421526u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Could not determine the validity of lobsystem {0}. Assembly is not fully trusted.", name);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2421527u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Could not determine the validity of lobsystem {0} : {1}", name, ex.ToString());
				result = false;
			}
		}
		return result;
	}

	private void LogSqmData(ILobSystem lobSystem, ILobSystemInstance lobSystemInstance, ISystemUtility systemUtility)
	{
		uint systemType = (uint)lobSystem.SystemType;
		uint num = ((SPAppRequestContext.Current != null) ? 1u : 2u);
		string authModePropertyName = BdcModelFileUtil.GetAuthModePropertyName(lobSystem.SystemType);
		uint num2 = 0u;
		if (!string.IsNullOrEmpty(authModePropertyName))
		{
			INamedPropertyDictionary properties = lobSystemInstance.GetProperties();
			if (properties.ContainsKey(authModePropertyName))
			{
				string value = (string)lobSystemInstance.GetProperties()[authModePropertyName];
				if (Enum.TryParse<SqmConstants.SqmLobAuthenticationMode>(value, ignoreCase: true, out var result))
				{
					num2 = (uint)result;
				}
			}
		}
		uint num3 = (SPAppAdministrationSecurityContext.CheckIfInClientRequest() ? 1u : 2u);
		AbstractSystemUtility abstractSystemUtility = systemUtility as AbstractSystemUtility;
		SqmConstants.LobHostLocationType lobHostLocationType = SqmConstants.LobHostLocationType.Intranet;
		if (abstractSystemUtility != null)
		{
			string lobServerName = abstractSystemUtility.GetLobServerName(lobSystemInstance);
			lobHostLocationType = ((!CommonUtility.IsIntranetAddress(lobServerName)) ? SqmConstants.LobHostLocationType.Internet : SqmConstants.LobHostLocationType.Intranet);
		}
		ULS.SendTraceTag(2109590u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Sqm Data - SystemType: {0}, EctScope: {1}, AuthMode: {2}, CallerType: {3}, LobHostType: {4}.", systemType, num, num2, num3, (uint)lobHostLocationType);
		uint[] values = new uint[5]
		{
			systemType,
			num2,
			(uint)lobHostLocationType,
			num3,
			num
		};
		SQM.AddToStream(SQMDP.DATAID_NBR_OF_BDC_TRANSACTIONS, ref values);
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	private void ExecuteInternalWithAuthNFailureRetry(ISystemUtility systemUtility, IMethodInstance methodInstanceToExecute, IMethod methodToExecute, ILobSystemInstance lobSystemInstance, ILobSystem lobSystem, IParameterCollection nonReturnParameters, object[] overrideArgs)
	{
		LobSystemInstanceRuntime.EnsureSystemTypeIsEnabled(lobSystemInstance);
		bool flag = false;
		try
		{
			ApplySystemLevelFilters(lobSystemInstance, lobSystem, methodInstanceToExecute, methodToExecute, nonReturnParameters, ref overrideArgs);
			flag = true;
			using (new SPMonitoredScope("systemUtility.ExecuteStatic: " + lobSystemInstance.Name + " : " + methodInstanceToExecute.Name))
			{
				SQM.DpIncrementOne(SQMDP.DATAID_BDCCALLS);
				systemUtility.ExecuteStatic(methodInstanceToExecute, lobSystemInstance, overrideArgs, ExecutionContext.Current);
			}
		}
		catch (SsoAuthenticationException ex)
		{
			bool flag2 = false;
			INamedPropertyDictionary properties = lobSystemInstance.GetProperties();
			if (properties.ContainsKey("SsoProviderImplementation"))
			{
				ULS.SendTraceTag(1714840940u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Handling SSO AuthenticationException since SSO Provider is available for LobSystemInstance '" + lobSystemInstance.Name + "'");
				ISecureStoreProvider ssoProvider = LobSystemInstancePropertyParser.GetSsoProvider(properties, "SsoProviderImplementation");
				try
				{
					using (new SPMonitoredScope("BdcSoapClientProtocolExtension.GetSsoApplicationCredentials: ssoProvider.DeleteCredentials: ssoProviderType : " + ssoProvider.GetType()))
					{
						ssoProvider.DeleteCredentials(ex.TargetApplication);
						ULS.SendTraceTag(1714840941u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Deleted SSO credentials");
					}
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1714840942u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Delete credentials failed: " + ex2.ToString());
					flag2 = true;
				}
				if (flag2)
				{
					throw;
				}
				if (!flag)
				{
					ULS.SendTraceTag(1731343205u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Retrying setting System Filter values after deleting credentials.");
					ApplySystemLevelFilters(lobSystemInstance, lobSystem, methodInstanceToExecute, methodToExecute, nonReturnParameters, ref overrideArgs);
				}
				else
				{
					ULS.SendTraceTag(1714840943u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Retrying '" + methodInstanceToExecute.Name + "' after deleting credentials.");
				}
				systemUtility.ExecuteStatic(methodInstanceToExecute, lobSystemInstance, overrideArgs, ExecutionContext.Current);
				return;
			}
			throw;
		}
	}

	protected virtual void ClearSensitiveFilters(ILobSystemInstance lobSystemInstance, ILobSystem lobSystem, IMethodInstance methodInstanceToExecute, IMethod methodToExecute, IParameterCollection nonReturnParameters, ref object[] overrideArgs)
	{
		IFilterDescriptorCollection systemFilterDescriptors = methodToExecute.GetSystemFilterDescriptors();
		foreach (IFilterDescriptor item in systemFilterDescriptors)
		{
			if (item.GetMethod().Id != methodToExecute.Id)
			{
				throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs7"));
			}
			ITypeDescriptorCollection typeDescriptors = item.GetTypeDescriptors();
			if (item.Type != FilterType.Username && item.Type != FilterType.Password && item.Type != FilterType.SsoTicket)
			{
				continue;
			}
			foreach (ITypeDescriptor item2 in typeDescriptors)
			{
				IParameter parameter = item2.GetParameter();
				for (int i = 0; i < nonReturnParameters.Count; i++)
				{
					if (nonReturnParameters[i].Id == parameter.Id)
					{
						nonReturnParameters[i].TypeReflector.Set(item2, nonReturnParameters[i].GetRootTypeDescriptor(), ref overrideArgs[parameter.OrdinalNumber], null);
					}
				}
			}
		}
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	protected virtual void ApplySystemLevelFilters(ILobSystemInstance lobSystemInstance, ILobSystem lobSystem, IMethodInstance methodInstanceToExecute, IMethod methodToExecute, IParameterCollection nonReturnParameters, ref object[] overrideArgs)
	{
		string username = null;
		string password = null;
		IFilterDescriptorCollection systemFilterDescriptors = methodToExecute.GetSystemFilterDescriptors();
		foreach (IFilterDescriptor item in systemFilterDescriptors)
		{
			if (item.GetMethod().Id != methodToExecute.Id)
			{
				throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs7"));
			}
			ITypeDescriptorCollection typeDescriptors = item.GetTypeDescriptors();
			SystemFilter systemFilter = null;
			try
			{
				systemFilter = Activator.CreateInstance(item.FilterType, item) as SystemFilter;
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
			if (systemFilter == null)
			{
				continue;
			}
			if (item.Type == FilterType.Username)
			{
				if (username == null)
				{
					GetSecondarySsoApplicationCredentials(lobSystemInstance.GetProperties(), out username, out password);
				}
				((UsernameCredentialFilter)systemFilter).SetValue(username);
			}
			else if (item.Type == FilterType.Password)
			{
				if (password == null)
				{
					GetSecondarySsoApplicationCredentials(lobSystemInstance.GetProperties(), out username, out password);
				}
				((PasswordCredentialFilter)systemFilter).SetValue(password);
			}
			else if (item.Type == FilterType.SsoTicket)
			{
				ISecureStoreProvider ssoProvider = LobSystemInstancePropertyParser.GetSsoProvider(lobSystemInstance.GetProperties(), "SsoProviderImplementation");
				string value = ssoProvider.IssueTicket();
				((SsoTicketFilter)systemFilter).SetValue(value);
			}
			else
			{
				systemFilter.SetValue();
			}
			foreach (ITypeDescriptor item2 in typeDescriptors)
			{
				IParameter parameter = item2.GetParameter();
				for (int i = 0; i < nonReturnParameters.Count; i++)
				{
					if (nonReturnParameters[i].Id == parameter.Id)
					{
						nonReturnParameters[i].TypeReflector.Set(item2, nonReturnParameters[i].GetRootTypeDescriptor(), ref overrideArgs[parameter.OrdinalNumber], systemFilter[item2]);
					}
				}
			}
		}
	}

	private void GetSecondarySsoApplicationCredentials(INamedPropertyDictionary lobSystemInstanceProperties, out string username, out string password)
	{
		username = null;
		password = null;
		string ssoApplicationId = LobSystemInstancePropertyParser.GetSsoApplicationId(lobSystemInstanceProperties, "SecondarySsoApplicationId");
		ISecureStoreProvider ssoProvider = LobSystemInstancePropertyParser.GetSsoProvider(lobSystemInstanceProperties, "SsoProviderImplementation");
		if (ssoApplicationId != null && ssoProvider == null)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_CantSetSecondarySsoAppIdWithoutProvider")));
		}
		try
		{
			using SecureStoreCredentialCollection secureStoreCredentialCollection = ssoProvider.GetRestrictedCredentials(ssoApplicationId);
			IntPtr ptr = (IntPtr)0;
			if (secureStoreCredentialCollection == null)
			{
				return;
			}
			foreach (ISecureStoreCredential item in secureStoreCredentialCollection)
			{
				switch (item.CredentialType)
				{
				case SecureStoreCredentialType.UserName:
				case SecureStoreCredentialType.WindowsUserName:
					try
					{
						if (item.Credential != null)
						{
							ptr = Marshal.SecureStringToBSTR(item.Credential);
							username = Marshal.PtrToStringBSTR(ptr);
						}
					}
					finally
					{
						Marshal.FreeBSTR(ptr);
					}
					break;
				case SecureStoreCredentialType.Password:
				case SecureStoreCredentialType.WindowsPassword:
					try
					{
						if (item.Credential != null)
						{
							ptr = Marshal.SecureStringToBSTR(item.Credential);
							password = Marshal.PtrToStringBSTR(ptr);
						}
					}
					finally
					{
						Marshal.FreeBSTR(ptr);
					}
					break;
				}
			}
		}
		catch (SecureStoreCredentialsNotFoundException ex)
		{
			throw new SsoAuthenticationException(ex.Message, ex, ex.TargetApplicationId, ex.CredentialManagementUrl);
		}
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	private ISystemUtility CreateSystemUtility(ILobSystem lobSystem)
	{
		try
		{
			return (ISystemUtility)Activator.CreateInstance(lobSystem.SystemUtilityType);
		}
		catch (MethodAccessException inner)
		{
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs3"), inner, lobSystem, "SystemUtilityType", ExceptionHelper.Instance);
		}
		catch (MissingMethodException inner2)
		{
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs4"), inner2, lobSystem, "SystemUtilityType", ExceptionHelper.Instance);
		}
		catch (MemberAccessException inner3)
		{
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs5"), inner3, lobSystem, "SystemUtilityType", ExceptionHelper.Instance);
		}
		catch (NotSupportedException inner4)
		{
			throw new InvalidMetadataObjectException(null, inner4, lobSystem, "SystemUtilityType", ExceptionHelper.Instance);
		}
		catch (ArgumentException inner5)
		{
			throw new InvalidMetadataObjectException(null, inner5, lobSystem, "SystemUtilityType", ExceptionHelper.Instance);
		}
		catch (InvalidCastException inner6)
		{
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs6"), inner6, lobSystem, "SystemUtilityType", ExceptionHelper.Instance);
		}
		catch (TargetInvocationException ex)
		{
			if (PortalLog.ShouldLog(PortalLogLevel.Critical, ULSCat.msoulscat_SPS_BusinessData))
			{
				PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, "Error while instantiating SystemUtility Type: " + lobSystem.SystemUtilityType.AssemblyQualifiedName);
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
	}

	protected static void ApplyFilters(object[] defaultParameterInstances, IFilterCollection filterCollection, IMethod method, IParameterCollection nonReturnParameters)
	{
		foreach (FilterBase item in filterCollection)
		{
			if (item is IOutputFilter && !(item is IUserInputFilter))
			{
				continue;
			}
			IFilterDescriptor filterDescriptor = item.FilterDescriptor;
			if (filterDescriptor.GetMethod().Id != method.Id)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs19"), new object[2]
				{
					filterDescriptor.GetMethod().Name,
					method.Name
				}));
			}
			ITypeDescriptorCollection typeDescriptors = filterDescriptor.GetTypeDescriptors();
			foreach (ITypeDescriptor item2 in typeDescriptors)
			{
				IParameter parameter = item2.GetParameter();
				for (int i = 0; i < nonReturnParameters.Count; i++)
				{
					if (nonReturnParameters[i].Id == parameter.Id)
					{
						ITypeDescriptor rootTypeDescriptor = nonReturnParameters[i].GetRootTypeDescriptor();
						ITypeReflector typeReflector = nonReturnParameters[i].TypeReflector;
						if (rootTypeDescriptor.Id == item2.Id)
						{
							defaultParameterInstances[parameter.OrdinalNumber] = RuleInterpretingTypeReflector.SetParameterRootValue(item2, item[item2]);
						}
						else
						{
							typeReflector.Set(item2, rootTypeDescriptor, ref defaultParameterInstances[parameter.OrdinalNumber], item[item2]);
						}
					}
				}
			}
		}
	}

	protected static void SetOutputFilters(IFilterCollection filters, object[] parameterValues)
	{
		foreach (IFilter filter in filters)
		{
			if (filter is IOutputFilter outputFilter)
			{
				IParameter parameter = outputFilter.OutputTypeDescriptor.GetParameter();
				if (filter is OutputFilter outputFilter2)
				{
					outputFilter2.SetOutputRootAdapterObject(parameterValues[parameter.OrdinalNumber]);
				}
				else if (filter is InputOutputFilter inputOutputFilter)
				{
					inputOutputFilter.SetOutputRootAdapterObject(parameterValues[parameter.OrdinalNumber]);
				}
			}
		}
	}

	public string GetActionUrl(IInstance thisInstance, IAction action)
	{
		if (action == null)
		{
			throw new ArgumentNullException("action");
		}
		INamedActionParameterDictionary actionParameters = action.GetActionParameters();
		if (actionParameters.Count > 0)
		{
			if (action.GetDataClass().Id != thisInstance.DataClass.Id)
			{
				throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_ActionIsFromAnotherEntity"));
			}
			IEntityInstance entityInstance = thisInstance as IEntityInstance;
			if (!action.DoesWorkWith(thisInstance.ViewDefinition))
			{
				bool flag = false;
				if (entityInstance != null)
				{
					foreach (IMethodInstance value3 in entityInstance.Entity.GetMethodInstances(MethodInstanceType.SpecificFinder).Values)
					{
						IView specificFinderView = entityInstance.Entity.GetSpecificFinderView(value3.Name);
						if (action.DoesWorkWith(specificFinderView))
						{
							thisInstance = entityInstance.SwitchView(value3.Name, readNow: false);
							flag = true;
							break;
						}
					}
				}
				if (!flag)
				{
					throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_ActionCannotWorkWithView"));
				}
			}
			object[] array = new object[actionParameters.Count];
			for (int i = 0; i < actionParameters.Count; i++)
			{
				IActionParameter value = actionParameters[i].Value;
				INamedPropertyDictionary properties = value.GetProperties();
				if (properties.TryGetValue("IdOrdinal", out var value2))
				{
					byte? b = value2 as byte?;
					if (b.HasValue)
					{
						if (entityInstance == null)
						{
							throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_ActionParameterIdentifierRequiresEntity"));
						}
						if (entityInstance.Entity.GetIdentifierCount() <= b.Value)
						{
							throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_ActionParameterIdentifierIndexOutOfRange"), value2, entityInstance.Entity.Name, entityInstance.Entity.Namespace, entityInstance.Entity.GetIdentifierCount(), entityInstance.Entity.GetIdentifierCount() - 1));
						}
						array[i] = entityInstance.GetIdentity().GetIdentifierValues()[b.Value];
					}
				}
				else
				{
					array[i] = thisInstance[value.Name];
				}
			}
			string[] array2 = new string[array.Length];
			for (int j = 0; j < array2.Length; j++)
			{
				array2[j] = HttpUtility.UrlEncode(string.Format(CultureInfo.CurrentCulture, "{0}", new object[1] { array[j] }));
			}
			return string.Format(CultureInfo.CurrentCulture, action.Url, array2);
		}
		return action.Url;
	}

	public bool DoesActionWorkWithView(IAction thisAction, IView view)
	{
		if (view.Entity.Id != thisAction.GetDataClass().Id)
		{
			return false;
		}
		foreach (IActionParameter value2 in thisAction.GetActionParameters().Values)
		{
			if (view.Verify(value2.Name))
			{
				continue;
			}
			INamedPropertyDictionary properties = value2.GetProperties();
			if (!properties.TryGetValue("IdOrdinal", out var value))
			{
				return false;
			}
			byte? b = value as byte?;
			if (!b.HasValue)
			{
				return false;
			}
			if (view.Entity.GetIdentifierCount() <= b)
			{
				return false;
			}
			bool flag = false;
			foreach (IField field in view.Fields)
			{
				if (!field.TypeDescriptor.ContainsIdentifier)
				{
					continue;
				}
				if (field.TypeDescriptor.IsLeaf() && !field.TypeDescriptor.IsAssociationSet)
				{
					IIdentifier identifier = field.TypeDescriptor.GetIdentifier();
					int ordinalNumber = identifier.OrdinalNumber;
					byte? b2 = b;
					if (ordinalNumber == b2.GetValueOrDefault() && b2.HasValue && identifier.GetEntity().Id == view.Entity.Id)
					{
						flag = true;
						break;
					}
					continue;
				}
				ITypeDescriptorCollection typeDescriptorsWithIdentifiers = TypeDescriptorRuntime.Instance.GetTypeDescriptorsWithIdentifiers(field.TypeDescriptor);
				foreach (ITypeDescriptor item in typeDescriptorsWithIdentifiers)
				{
					if (!item.IsAssociationSet)
					{
						IIdentifier identifier2 = item.GetIdentifier();
						int ordinalNumber2 = identifier2.OrdinalNumber;
						byte? b3 = b;
						if (ordinalNumber2 == b3.GetValueOrDefault() && b3.HasValue && identifier2.GetEntity().Id == view.Entity.Id)
						{
							flag = true;
							break;
						}
					}
				}
				if (flag)
				{
					break;
				}
			}
			if (!flag)
			{
				return false;
			}
		}
		return true;
	}

	private void CheckIfAppIsAuthorizedToUseConnection(ILobSystemInstance lobSystemInstance)
	{
		string appIdentifier = string.Empty;
		bool flag = false;
		string text = string.Empty;
		bool flag2 = lobSystemInstance.GetLobSystem().Catalog is DatabaseBackedMetadataCatalog;
		if (BdcClientUtil.IsAppScopedRequestContext(lobSystemInstance.GetLobSystem().Catalog, out appIdentifier))
		{
			if (flag2 && !SPSecurity.ImpersonatingSelf)
			{
				text = SPResource.GetString("TenantScopedEctAccessDenied");
			}
			else if (lobSystemInstance.GetProperties().ContainsKey("SecondarySsoApplicationId"))
			{
				text = SPResource.GetString("SecondarySsoTargetApplicationAccessDenied", appIdentifier, lobSystemInstance.Name);
			}
			else if (lobSystemInstance.GetProperties().ContainsKey("SsoApplicationId"))
			{
				if (lobSystemInstance.GetLobSystem().SystemType == SystemType.Database)
				{
					string strA = lobSystemInstance.GetProperties()["SsoApplicationId"] as string;
					string[] permissibleTargetApplicationsForApp = SPBdcConnectionAppPermissionProvider.GetPermissibleTargetApplicationsForApp(SPServiceContext.Current, appIdentifier);
					string[] array = permissibleTargetApplicationsForApp;
					foreach (string strB in array)
					{
						if (string.Compare(strA, strB, StringComparison.Ordinal) == 0)
						{
							flag = true;
							break;
						}
					}
				}
				if (!flag)
				{
					text = SPResource.GetString("SsoTargetApplicationAccessDenied", appIdentifier, lobSystemInstance.Name);
				}
			}
			else if (lobSystemInstance.GetProperties().ContainsKey("ODataConnectionSettingsId"))
			{
				string connectionSettingsId = lobSystemInstance.GetProperties()["ODataConnectionSettingsId"] as string;
				SPBdcConnectionAppPermissionProvider.CheckIfAppIsAuthorizedToUseConnection(appIdentifier, connectionSettingsId, ConnectionSettingsType.OData);
				flag = true;
			}
			else if (lobSystemInstance.GetProperties().ContainsKey("ODataExtensionProvider"))
			{
				text = SPResource.GetString("ExtensionProviderAccessDenied", appIdentifier, lobSystemInstance.Name);
			}
			else
			{
				flag = true;
			}
		}
		else
		{
			flag = true;
		}
		if (!flag)
		{
			ULS.SendTraceTag(1667091u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, text);
			throw new UnauthorizedAccessException(text);
		}
	}

	private void LogAppCallForAnalytics(ILobSystem lobSystem)
	{
		string appIdentifier = string.Empty;
		if (BdcClientUtil.IsAppScopedRequestContext(lobSystem.Catalog, out appIdentifier) && lobSystem.Catalog is FileBackedMetadataCatalog { AppInstance: { } appInstance })
		{
			using SPSite site = new SPSite(appInstance.SiteId);
			SPAppAnalyticsUtility.LogInstanceEvent(site, AppAnalyticsEventId.AppBCSCalls, appInstance.App.ProductId, appInstance.Id);
		}
	}
}

using System;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.Office.Server.ApplicationRegistry.Runtime;
using Microsoft.Office.Server.Auditing;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents the base class for all entities.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DataClass : AccessControlledMetadataObject
{
	/// <summary>Represents the name of the Metadata Property used to define the fully-qualified type name of the ISsoProvider implementation that stores credentials used to call the Web service and that retrieves the secondary SSO credentials if used.</summary>
	public const string SsoProviderImplementationPropertyName = "SsoProviderImplementation";

	/// <summary>Represents the ID of the single sign-on (SSO) enterprise application definition that stores credentials used Username filter and Password filter.</summary>
	public const string SecondarySsoApplicationIdPropertyName = "SecondarySsoApplicationId";

	internal const string LobSystemIdFieldName = "lobSystemId";

	private static IDataClassMaterializer dataClassMaterializer = MaterializerFactory.CreateDataClassMaterializer();

	private static ILobSystemMaterializer lobSystemMaterializer = MaterializerFactory.CreateLobSystemMaterializer();

	private static IMethodInstanceMaterializer methodInstanceMaterializer = MaterializerFactory.CreateMethodInstanceMaterializer();

	private static IMethodMaterializer methodMaterializer = MaterializerFactory.CreateMethodMaterializer();

	private object syncRoot1 = new object();

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private uint lobSystemId;

	private uint[] methodIds;

	private uint methodCacheInvalidationStamp;

	private uint[] methodInstanceIds;

	private uint methodInstanceCacheInvalidationStamp;

	internal DataClass()
	{
		Initialize();
	}

	/// <summary>Gets a <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataClass" /> object given its ID.</summary>
	/// <returns>A DataClass object.</returns>
	/// <param name="metadataObjectId">The ID of the DataClass (entity) object.</param>
	public static DataClass GetById(uint metadataObjectId)
	{
		return (DataClass)dataClassMaterializer.GetById(metadataObjectId);
	}

	/// <summary>Executes a method instance on the business application.</summary>
	/// <returns>An object containing the entity instances returned by the method instance. Sometimes a scalar value may also be returned if the Method Instance type is Scalar.</returns>
	/// <param name="methodInstanceToExecute">
	///   <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object to execute.</param>
	/// <param name="lobSystemInstance">The <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> object this entity belongs to.</param>
	public virtual object Execute(MethodInstance methodInstanceToExecute, LobSystemInstance lobSystemInstance)
	{
		if (methodInstanceToExecute == null)
		{
			throw new ArgumentNullException("methodInstanceToExecute");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		LobSystem lobSystem = lobSystemInstance.GetLobSystem();
		if (lobSystem.Id != GetLobSystem().Id)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_DataClass_cs0), "lobSystemInstance");
		}
		Method method = methodInstanceToExecute.GetMethod();
		if (method.GetDataClass().Id != base.Id)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_DataClass_cs1), "methodInstanceToExecute");
		}
		ParameterCollection inputParameters = method.GetInputParameters();
		object[] overrideArgs = method.CreateDefaultParameterInstancesInternal(methodInstanceToExecute, inputParameters);
		return ExecuteInternal(lobSystemInstance, lobSystemInstance.GetLobSystem(), methodInstanceToExecute, method, inputParameters, ref overrideArgs);
	}

	/// <summary>Overrides the arguments and executes a method instance on the business application.</summary>
	/// <returns>An object containing the entity instances returned by the method instance. Sometimes a scalar value may also be returned if the Method Instance type is Scalar.</returns>
	/// <param name="methodInstanceToExecute">
	///   <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object to execute.</param>
	/// <param name="lobSystemInstance">The <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> object this entity belongs to.</param>
	/// <param name="overrideArgs">Overridden arguments.</param>
	public virtual object Execute(MethodInstance methodInstanceToExecute, LobSystemInstance lobSystemInstance, ref object[] overrideArgs)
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
		LobSystem lobSystem = lobSystemInstance.GetLobSystem();
		if (lobSystem.Id != GetLobSystem().Id)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_DataClass_cs0), "lobSystemInstance");
		}
		Method method = methodInstanceToExecute.GetMethod();
		if (method.GetDataClass().Id != base.Id)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_DataClass_cs1), "methodInstanceToExecute");
		}
		ParameterCollection inputParameters = method.GetInputParameters();
		if (overrideArgs.Length != inputParameters.Count)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_DataClass_cs2), "overrideArgs");
		}
		return ExecuteInternal(lobSystemInstance, lobSystem, methodInstanceToExecute, method, inputParameters, ref overrideArgs);
	}

	internal virtual object ExecuteInternal(LobSystemInstance lobSystemInstance, LobSystem lobSystem, MethodInstance methodInstanceToExecute, Method methodToExecute, ParameterCollection inputParameters, ref object[] overrideArgs)
	{
		ApplySystemLevelFilters(lobSystemInstance, lobSystem, methodInstanceToExecute, methodToExecute, inputParameters, ref overrideArgs);
		if (!methodInstanceToExecute.GetAccessControlList().AccessCheck(BdcRights.Execute))
		{
			throw new AccessDeniedException(methodInstanceToExecute.GetAccessControlList(), methodInstanceToExecute.GetType(), methodInstanceToExecute.Name);
		}
		ISystemUtility systemUtility = null;
		checked
		{
			try
			{
				systemUtility = (ISystemUtility)Activator.CreateInstance(lobSystem.SystemUtilityType);
			}
			catch (MethodAccessException inner)
			{
				throw new InvalidMetadataObjectException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_DataClass_cs3), inner, lobSystem, "SystemUtilityType");
			}
			catch (MissingMethodException inner2)
			{
				throw new InvalidMetadataObjectException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_DataClass_cs4), inner2, lobSystem, "SystemUtilityType");
			}
			catch (MemberAccessException inner3)
			{
				throw new InvalidMetadataObjectException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_DataClass_cs5), inner3, lobSystem, "SystemUtilityType");
			}
			catch (NotSupportedException inner4)
			{
				throw new InvalidMetadataObjectException(null, inner4, lobSystem, "SystemUtilityType");
			}
			catch (ArgumentException inner5)
			{
				throw new InvalidMetadataObjectException(null, inner5, lobSystem, "SystemUtilityType");
			}
			catch (InvalidCastException inner6)
			{
				throw new InvalidMetadataObjectException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_DataClass_cs6), inner6, lobSystem, "SystemUtilityType");
			}
			catch (TargetInvocationException ex)
			{
				if (PortalLog.ShouldLog(PortalLogLevel.Critical, ULSCat.msoulscat_SPS_BusinessData))
				{
					PortalLog.LogStringTag(925986678u, ULSCat.msoulscat_SPS_BusinessData, "Error while instantiating SystemUtility Type: " + lobSystem.SystemUtilityType.AssemblyQualifiedName);
					Exception ex2 = ex;
					int num = 1;
					while (ex2 != null)
					{
						PortalLog.LogStringTag(925986679u, ULSCat.msoulscat_SPS_BusinessData, "Inner exception " + num + ": ");
						PortalLog.LogStringTag(925986680u, ULSCat.msoulscat_SPS_BusinessData, ex2.ToString());
						ex2 = ex2.InnerException;
						num++;
					}
				}
				throw ex.InnerException;
			}
			if (systemUtility == null)
			{
				throw new InvalidMetadataObjectException(lobSystem, "SystemUtilityType");
			}
			DataClass dataClass = methodToExecute.GetDataClass();
			NamedPropertyDictionary namedPropertyDictionary = dataClass.GetProperties();
			object obj = true;
			if (namedPropertyDictionary.ContainsKey("Audit"))
			{
				obj = namedPropertyDictionary["Audit"];
			}
			if (!(obj is bool) || (bool)obj)
			{
				Microsoft.Office.Server.Auditing.Audit.LogEvent(SqlSessionProvider.Instance().GetSqlSession(), Source.BusinessDataCatalog, methodInstanceToExecute.Id, Operation.Execute, Result.None);
			}
			systemUtility.ExecuteStatic(methodInstanceToExecute, lobSystemInstance, ref overrideArgs);
			if (!(obj is bool) || (bool)obj)
			{
				Microsoft.Office.Server.Auditing.Audit.LogEvent(SqlSessionProvider.Instance().GetSqlSession(), Source.BusinessDataCatalog, methodInstanceToExecute.Id, Operation.Execute, Result.Success);
			}
			object result = null;
			Parameter parameter = methodInstanceToExecute.GetReturnTypeDescriptor().GetParameter();
			ParameterCollection parameters = methodToExecute.GetParameters();
			for (int i = 0; i < parameters.Count; i++)
			{
				Parameter parameter2 = parameters[i];
				if (parameter.Id == parameter2.Id)
				{
					result = overrideArgs[i];
					break;
				}
			}
			return result;
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystem" /> object this <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataClass" /> object (entity) belongs to.</summary>
	/// <returns>An LobSystem object.</returns>
	public LobSystem GetLobSystem()
	{
		return (LobSystem)lobSystemMaterializer.GetById(lobSystemId);
	}

	/// <summary>Gets the methods available for this <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataClass" /> object (entity).</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.NamedMethodDictionary" /> object.</returns>
	public NamedMethodDictionary GetMethods()
	{
		if (methodIds == null || methodCacheInvalidationStamp != methodMaterializer.CacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (methodIds == null || methodCacheInvalidationStamp != methodMaterializer.CacheInvalidationStamp)
				{
					methodIds = methodMaterializer.GetMethodIdsForDataClass(base.Id);
					methodCacheInvalidationStamp = methodMaterializer.CacheInvalidationStamp;
				}
			}
		}
		return methodMaterializer.GetNamedMethodDictionary(methodIds);
	}

	/// <summary>Gets the method instances available for this <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataClass" /> object (entity).</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.NamedMethodInstanceDictionary" /> object.</returns>
	public NamedMethodInstanceDictionary GetMethodInstances()
	{
		if (methodInstanceIds == null || methodInstanceCacheInvalidationStamp != methodInstanceMaterializer.CacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (methodInstanceIds == null || methodInstanceCacheInvalidationStamp != methodInstanceMaterializer.CacheInvalidationStamp)
				{
					methodInstanceIds = methodInstanceMaterializer.GetMethodInstanceIdsForDataClass(base.Id);
					methodInstanceCacheInvalidationStamp = methodInstanceMaterializer.CacheInvalidationStamp;
				}
			}
		}
		return methodInstanceMaterializer.GetNamedMethodInstanceDictionary(methodInstanceIds);
	}

	/// <summary>Initializes this <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataClass" /> instance.</summary>
	protected new void Initialize()
	{
		lobSystemId = 0u;
		methodIds = null;
		methodCacheInvalidationStamp = uint.MaxValue;
		methodInstanceIds = null;
		methodInstanceCacheInvalidationStamp = uint.MaxValue;
	}

	/// <param name="lobSystemInstance">The <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance" /> object this entity belongs to.</param>
	/// <param name="lobSystem">The <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystem" /> object this entity belongs to. </param>
	/// <param name="methodInstanceToExecute">
	///   <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object to execute.</param>
	/// <param name="methodToExecute">
	///   <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Method" />object to execute.</param>
	/// <param name="inputParameters">Input parameters to the method instance.</param>
	/// <param name="overrideArgs">Overridden arguments.</param>
	protected virtual void ApplySystemLevelFilters(LobSystemInstance lobSystemInstance, LobSystem lobSystem, MethodInstance methodInstanceToExecute, Method methodToExecute, ParameterCollection inputParameters, ref object[] overrideArgs)
	{
		string username = null;
		string password = null;
		FilterDescriptorCollection systemFilterDescriptors = methodToExecute.GetSystemFilterDescriptors();
		checked
		{
			foreach (FilterDescriptor item in systemFilterDescriptors)
			{
				if (item.GetMethod().Id != methodToExecute.Id)
				{
					throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_DataClass_cs7));
				}
				TypeDescriptorCollection typeDescriptors = item.GetTypeDescriptors();
				SystemFilter systemFilter = null;
				try
				{
					systemFilter = Activator.CreateInstance(item.FilterType, item) as SystemFilter;
				}
				catch (TargetInvocationException ex)
				{
					if (PortalLog.ShouldLog(PortalLogLevel.Critical, ULSCat.msoulscat_SPS_BusinessData))
					{
						PortalLog.LogStringTag(925986681u, ULSCat.msoulscat_SPS_BusinessData, "Error while instantiating Filter Type: " + item.FilterType.AssemblyQualifiedName);
						Exception ex2 = ex;
						int num = 1;
						while (ex2 != null)
						{
							PortalLog.LogStringTag(925986682u, ULSCat.msoulscat_SPS_BusinessData, "Inner exception " + num + ": ");
							PortalLog.LogStringTag(925986864u, ULSCat.msoulscat_SPS_BusinessData, ex2.ToString());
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
				if (item.FilterType.Equals(typeof(UsernameCredentialFilter)))
				{
					if (username == null)
					{
						GetSecondarySsoApplicationCredentials(lobSystemInstance.GetProperties(), out username, out password);
					}
					((UsernameCredentialFilter)systemFilter).SetValue(username);
				}
				else if (item.FilterType.Equals(typeof(PasswordCredentialFilter)))
				{
					if (password == null)
					{
						GetSecondarySsoApplicationCredentials(lobSystemInstance.GetProperties(), out username, out password);
					}
					((PasswordCredentialFilter)systemFilter).SetValue(password);
				}
				else if (item.FilterType.Equals(typeof(SsoTicketFilter)))
				{
					ISecureStoreProvider ssoProvider = LobSystemInstancePropertyParser.GetSsoProvider(lobSystemInstance.GetProperties(), "SsoProviderImplementation");
					string value = ssoProvider.IssueTicket();
					((SsoTicketFilter)systemFilter).SetValue(value);
				}
				else
				{
					systemFilter.SetValue();
				}
				foreach (TypeDescriptor item2 in typeDescriptors)
				{
					Parameter parameter = item2.GetParameter();
					for (int i = 0; i < inputParameters.Count; i++)
					{
						if (inputParameters[i].Id == parameter.Id)
						{
							inputParameters[i].TypeReflector.Set(item2, inputParameters[i].GetRootTypeDescriptor(), ref overrideArgs[i], systemFilter[item2.Id]);
						}
					}
				}
			}
		}
	}

	private void GetSecondarySsoApplicationCredentials(NamedPropertyDictionary lobSystemInstanceProperties, out string username, out string password)
	{
		username = null;
		password = null;
		string ssoApplicationId = LobSystemInstancePropertyParser.GetSsoApplicationId(lobSystemInstanceProperties, "SecondarySsoApplicationId");
		ISecureStoreProvider ssoProvider = LobSystemInstancePropertyParser.GetSsoProvider(lobSystemInstanceProperties, "SsoProviderImplementation");
		if (ssoApplicationId != null && ssoProvider == null)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_DataClass_CantSetSecondarySsoAppIdWithoutProvider)));
		}
		using SecureStoreCredentialCollection secureStoreCredentialCollection = ssoProvider.GetRestrictedCredentials(ssoApplicationId);
		SecureString secureString = null;
		SecureString secureString2 = null;
		if (secureStoreCredentialCollection == null)
		{
			return;
		}
		foreach (ISecureStoreCredential item in secureStoreCredentialCollection)
		{
			if (item == null)
			{
				continue;
			}
			switch (item.CredentialType)
			{
			case SecureStoreCredentialType.UserName:
			case SecureStoreCredentialType.WindowsUserName:
				if (secureString == null)
				{
					secureString = item.Credential;
				}
				break;
			case SecureStoreCredentialType.Password:
			case SecureStoreCredentialType.WindowsPassword:
				if (secureString2 == null)
				{
					secureString2 = item.Credential;
				}
				break;
			}
			if (secureString2 != null && secureString != null)
			{
				break;
			}
		}
		IntPtr ptr = (IntPtr)0;
		if (secureString != null)
		{
			try
			{
				ptr = Marshal.SecureStringToBSTR(secureString);
				username = Marshal.PtrToStringBSTR(ptr);
			}
			finally
			{
				Marshal.FreeBSTR(ptr);
			}
		}
		if (secureString2 != null)
		{
			try
			{
				ptr = Marshal.SecureStringToBSTR(secureString2);
				password = Marshal.PtrToStringBSTR(ptr);
				return;
			}
			finally
			{
				Marshal.FreeBSTR(ptr);
			}
		}
	}
}

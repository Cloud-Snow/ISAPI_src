using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Reflection;
using System.Security;
using System.Security.Permissions;
using System.Security.Policy;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.BusinessData.Infrastructure.Throttle;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Data.Edm;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.OData;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal class ODataSystemUtility : AbstractSystemUtility, IAuthenticatedWork, ISystemProxyGenerator, ISystemPropertyValidator, IAdministrableSystem
{
	private static WebPermission webPermission = new WebPermission(PermissionState.Unrestricted);

	private WindowsAuthenticator windowsAuthenticator;

	private ODataServiceProxy serviceProxy;

	private ODataAuthenticationMode authenticationMode;

	public override ITypeReflector DefaultTypeReflector => ODataTypeReflector.Instance;

	IList<AdministrableProperty> IAdministrableSystem.AdministrableLobSystemProperties
	{
		get
		{
			List<AdministrableProperty> list = new List<AdministrableProperty>();
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_OData_ConnectionName"), "", typeof(string), "ODataConnectionSettingsId", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_OData_ServiceMetadataUrl"), "", typeof(Uri), "ODataServiceMetadataUrl", typeof(string), isRequired: true));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_OData_MetadataAuthenticationMode"), "", typeof(ODataAuthenticationMode), "ODataServiceMetadataAuthenticationMode", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_OData_SsoApplicationId"), "", typeof(string), "SsoApplicationId", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_OData_SecondarySsoApplicationId"), "", typeof(string), "SecondarySsoApplicationId", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_OData_SsoImplementation"), "", typeof(string), "SsoProviderImplementation", typeof(string), isRequired: false));
			return list;
		}
	}

	IList<AdministrableProperty> IAdministrableSystem.AdministrableLobSystemInstanceProperties
	{
		get
		{
			List<AdministrableProperty> list = new List<AdministrableProperty>();
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_OData_ConnectionName"), "", typeof(string), "ODataConnectionSettingsId", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_OData_ServiceUrl"), "", typeof(Uri), "ODataServiceUrl", typeof(string), isRequired: true));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_OData_ServiceAuthenticationMode"), "", typeof(ODataAuthenticationMode), "ODataServiceAuthenticationMode", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_OData_SsoApplicationId"), "", typeof(string), "SsoApplicationId", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_OData_SecondarySsoApplicationId"), "", typeof(string), "SecondarySsoApplicationId", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_OData_SsoImplementation"), "", typeof(string), "SsoProviderImplementation", typeof(string), isRequired: false));
			return list;
		}
	}

	public override void ExecuteStatic(IMethodInstance methodInstance, ILobSystemInstance lobSystemInstance, object[] args, IExecutionContext context)
	{
		ULS.SendTraceTag(84184u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataSystemUtility::ExecuteStatic called");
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
		Initialize(lobSystemInstance);
		if (authenticationMode.Equals(ODataAuthenticationMode.RevertToSelf))
		{
			windowsAuthenticator.ExecuteAfterRevertToSelf(new object[2] { methodInstance, args });
		}
		else
		{
			Execute(new object[2] { methodInstance, args });
		}
	}

	public object Execute(object[] args)
	{
		ULS.SendTraceTag(84185u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataSystemUtility::Execute called");
		IMethodInstance methodInstance = args[0] as IMethodInstance;
		object[] methodSignatureArgs = args[1] as object[];
		ExecuteInternal(methodInstance, ref methodSignatureArgs);
		return null;
	}

	private void ExecuteInternal(IMethodInstance methodInstance, ref object[] methodSignatureArgs)
	{
		if (methodInstance == null)
		{
			throw new ArgumentNullException("methodInstance");
		}
		if (methodSignatureArgs == null)
		{
			throw new ArgumentNullException("methodSignatureArgs");
		}
		SPCertificateValidator.SetServicePointManagerCertificateValidationPolicy();
		webPermission.Assert();
		IParameter parameter = null;
		object[] array = null;
		try
		{
			List<object> list = new List<object>(methodSignatureArgs.Length);
			ParameterCollection parameterCollection = new ParameterCollection(methodSignatureArgs.Length);
			IParameterCollection parameters = methodInstance.GetMethod().GetParameters();
			int num = 0;
			foreach (IParameter item in parameters)
			{
				if (item.Direction != DirectionType.Return)
				{
					list.Add(methodSignatureArgs[num]);
					parameterCollection.Add(item);
				}
				else
				{
					parameter = item;
				}
				num++;
			}
			array = list.ToArray();
			IMethod method = methodInstance.GetMethod();
			INamedPropertyDictionary properties = method.GetProperties();
			bool boolean = ODataSystemPropertyParser.GetBoolean(properties, "LogParameterValues", defaultValue: false);
			string text = method.LobName ?? method.Name;
			ULS.SendTraceTag(1679510u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Executing MethodInstance '" + methodInstance.Id + "' representing Web Method '" + text + "'");
			ULS.SendTraceTag(1679511u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Parameter Signature: " + DumpSignature(methodInstance.GetMethod()));
			ULS.SendTraceTag(1679512u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Parameter Values: ");
			if (boolean)
			{
				string[] array2 = DumpParameters(methodInstance.GetMethod(), array).Split(new char[1] { '\n' }, StringSplitOptions.RemoveEmptyEntries);
				string[] array3 = array2;
				foreach (string output in array3)
				{
					ULS.SendTraceTag(84189u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, output);
				}
			}
			object[] methodInputArgs = ((array != null && array.GetLength(0) == 0) ? null : array);
			object obj = serviceProxy.Execute(methodInstance, parameterCollection, methodInputArgs, parameter);
			if (parameter != null)
			{
				methodSignatureArgs[parameter.OrdinalNumber] = obj;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(84190u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "ODataSystemUtility::ExecuteInternal " + ex.ToString());
			ULS.SendTraceTag(84191u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Parameter Values used for execution: \n" + DumpParameters(methodInstance.GetMethod(), array));
			if (ex is BdcException)
			{
				throw;
			}
			throw new BdcException(ex.Message, ex);
		}
		finally
		{
			CodeAccessPermission.RevertAssert();
		}
	}

	public void ValidateLobSystemProperty(string name, ref object rawValue, string metadataObjectName, Type metadataObjectType)
	{
		ValidateAuthenticationModeProperty("ODataServiceMetadataAuthenticationMode", name, ref rawValue, metadataObjectName, metadataObjectType);
	}

	public void ValidateLobSystemInstanceProperty(string name, ref object rawValue, string metadataObjectName, Type metadataObjectType)
	{
		ValidateAuthenticationModeProperty("ODataServiceAuthenticationMode", name, ref rawValue, metadataObjectName, metadataObjectType);
	}

	private void ValidateAuthenticationModeProperty(string propertyName, string name, ref object rawValue, string metadataObjectName, Type metadataObjectType)
	{
		if (name.Equals(propertyName))
		{
			if (rawValue is ODataAuthenticationMode)
			{
				rawValue = rawValue.ToString();
			}
			if (!(rawValue is string text) || !Enum.IsDefined(typeof(ODataAuthenticationMode), text.Trim()))
			{
				throw new InvalidMetadataPropertyException(name, metadataObjectName, metadataObjectType, ExceptionHelper.Instance);
			}
		}
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	public virtual ProxyGenerationResult GenerateProxyAssembly(ILobSystemStruct lobSystemStruct, INamedPropertyDictionary lobSystemProperties)
	{
		if (lobSystemStruct == null)
		{
			throw new ArgumentNullException("lobSystemStruct");
		}
		ULS.SendTraceTag(841695u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Generating WCF Proxy Assembly in a parallel App Domain");
		SPCertificateValidator.SetServicePointManagerCertificateValidationPolicy();
		AppDomainSetup setupInformation = AppDomain.CurrentDomain.SetupInformation;
		PermissionSet grantSet = new PermissionSet(PermissionState.Unrestricted);
		Evidence securityInfo = new Evidence(new object[1]
		{
			new Zone(SecurityZone.MyComputer)
		}, new object[0]);
		AppDomain appDomain = AppDomain.CreateDomain(lobSystemStruct.Name, securityInfo, setupInformation, grantSet);
		object odataProxyGenerator = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			odataProxyGenerator = appDomain.CreateInstanceAndUnwrap(GetType().Assembly.FullName, "Microsoft.SharePoint.BusinessData.SystemSpecific.OData.ODataProxyGenerator", ignoreCase: false, BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic, null, null, null, null, null);
		});
		object[] array = null;
		try
		{
			Type type = odataProxyGenerator.GetType();
			MethodInfo method = type.GetMethod("GenerateProxyAssemblyInfo", BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic);
			IEdmModel metadata = null;
			string metadataXml = GetMetadataXml(lobSystemStruct, lobSystemProperties, out metadata);
			object[] parameters = new object[1] { metadataXml };
			array = (object[])method.Invoke(odataProxyGenerator, parameters);
		}
		catch (TargetInvocationException ex)
		{
			ULS.SendTraceTag(841696u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Error while generating proxy assembly in parallel AppDomain: ");
			Exception ex2 = ex;
			int num = 1;
			while (ex2 != null)
			{
				ULS.SendTraceTag(841697u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Inner exception " + num + ": ");
				ULS.SendTraceTag(841698u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, ex2.ToString());
				ex2 = ex2.InnerException;
				num++;
			}
			throw ex.InnerException;
		}
		finally
		{
			AppDomain.Unload(appDomain);
		}
		ProxyGenerationResult proxyGenerationResult = null;
		if (array != null)
		{
			byte[] compiledBytes = (byte[])array[0];
			string proxyAssemblyLocation = (string)array[1];
			if (!string.IsNullOrEmpty(proxyAssemblyLocation))
			{
				try
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						File.Delete(proxyAssemblyLocation);
					});
				}
				catch (IOException ex3)
				{
					ULS.SendTraceTag(1976077u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Unable to delete the generated proxy assembly on filesystem. Ignoring error and proceeding. Exception: " + ex3.ToString());
				}
			}
			ULS.SendTraceTag(841699u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Unloaded App Domain and deleted generated proxy assembly on filesystem");
			proxyGenerationResult = new ProxyGenerationResult();
			proxyGenerationResult.CompiledBytes = compiledBytes;
			proxyGenerationResult.SourceCode = (string)array[2];
		}
		return proxyGenerationResult;
	}

	internal static string GetMetadataXml(ILobSystemStruct lobSystemStruct, INamedPropertyDictionary lobSystemProperties, out IEdmModel metadata)
	{
		metadata = null;
		ULS.SendTraceTag(1337097u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "GetMetadataXml - Generating OData Metadata XML Started");
		ILoadController loadController = new LoadController(PersistedLoadControllerThrottleData.Instance);
		ILobSystem lobSystem = lobSystemStruct as ILobSystem;
		string appIdentifier = null;
		if (lobSystem != null && BdcClientUtil.IsAppScopedRequestContext(lobSystem.Catalog, out appIdentifier))
		{
			ValidateAppPermissionsToConnection(appIdentifier, lobSystemStruct.Name, lobSystemProperties);
		}
		ODataConnection oDataConnection = ODataConnectionFactory.CreateODataMetadataConnection(loadController, lobSystemStruct, lobSystemProperties);
		string text = string.Empty;
		using (IBCSODataResponse iBCSODataResponse = oDataConnection.ExecuteODataMetadataRequest())
		{
			using StreamReader streamReader = new StreamReader(iBCSODataResponse.GetStream());
			text = streamReader.ReadToEnd();
		}
		try
		{
			metadata = ODataLibHelper.GetMetadataEdmModel(text);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1442371u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Failed in validating the OData Metadata Xml. Unable to generate IEdmModel from the input Metadata xml. Exception Details : {0}", ex.ToString());
			throw new RuntimeException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataInvalidMetadata"), ex);
		}
		if (metadata == null)
		{
			ULS.SendTraceTag(2363457u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Failed in validating the OData Metadata Xml. Unable to generate IEdmModel from the input Metadata xml.");
			throw new RuntimeException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataInvalidMetadata"));
		}
		ULS.SendTraceTag(1337098u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "GetMetadataXml - Generating OData Metadata XML Completed");
		return text;
	}

	private static void ValidateAppPermissionsToConnection(string appIdentifier, string lobSystemName, INamedPropertyDictionary lobSystemProperties)
	{
		if (!lobSystemProperties.ContainsKey("ODataConnectionSettingsId"))
		{
			ODataAuthenticationMode oDataAuthenticationMode = ODataSystemPropertyParser.GetAuthenticationMode(lobSystemProperties, "ODataServiceMetadataAuthenticationMode");
			if (oDataAuthenticationMode != ODataAuthenticationMode.PassThrough && oDataAuthenticationMode != ODataAuthenticationMode.Anonymous)
			{
				throw new UnauthorizedAccessException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_CredentialsAccessDenied"), new object[3]
				{
					appIdentifier,
					"ODataServiceMetadataAuthenticationMode",
					string.Concat(ODataAuthenticationMode.PassThrough, ", ", ODataAuthenticationMode.Anonymous)
				}));
			}
			if (lobSystemProperties.ContainsKey("ODataExtensionProvider"))
			{
				throw new UnauthorizedAccessException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ExtensionProviderAccessDenied"), new object[2] { appIdentifier, lobSystemName }));
			}
		}
		else
		{
			string connectionSettingsId = (string)lobSystemProperties["ODataConnectionSettingsId"];
			SPBdcConnectionAppPermissionProvider.CheckIfAppIsAuthorizedToUseConnection(appIdentifier, connectionSettingsId, ConnectionSettingsType.ODataMetadata);
		}
	}

	private void Initialize(ILobSystemInstance lobSystemInstance)
	{
		windowsAuthenticator = new WindowsAuthenticator(this);
		serviceProxy = new ODataServiceProxy(lobSystemInstance);
		authenticationMode = ODataSystemPropertyParser.GetAuthenticationMode(lobSystemInstance.GetProperties(), "ODataServiceAuthenticationMode");
		ULS.SendTraceTag(1679513u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Initialized ODataSystemUtility for LobSystemInstance with Id '" + lobSystemInstance.Id + "'");
	}

	internal override string GetLobServerName(ILobSystemInstance lobSystemInstance)
	{
		string text = null;
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		try
		{
			Uri oDataUriForIntranetCheck = ODataConnectionFactory.GetODataUriForIntranetCheck(lobSystemInstance);
			return oDataUriForIntranetCheck.Host;
		}
		catch (UriFormatException ex)
		{
			ULS.SendTraceTag(843906u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Invalid LobsystemInstance name. The exception message is {0}", ex.Message);
			throw;
		}
	}
}

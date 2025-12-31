using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Reflection;
using System.Security;
using System.Security.Authentication;
using System.Security.Permissions;
using System.Security.Policy;
using System.Security.Principal;
using System.ServiceModel;
using System.ServiceModel.Channels;
using System.ServiceModel.Description;
using System.ServiceModel.Security;
using System.Text;
using System.Threading;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.BusinessData.Infrastructure.Throttle;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.BusinessData.SystemSpecific;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.SystemSpecific.WebService;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.Wcf;

internal class WcfSystemUtility : AbstractSystemUtility, IAuthenticatedWork, ISystemProxyGenerator, IAdministrableSystem
{
	internal const string RetriableFaultSubcodeName = "RetriableFault";

	private static WebPermission webPermission = new WebPermission(PermissionState.Unrestricted);

	private ILoadController loadController;

	private bool initialized;

	public override ITypeReflector DefaultTypeReflector => WebServiceTypeReflector.Instance;

	public IList<AdministrableProperty> AdministrableLobSystemProperties
	{
		get
		{
			List<AdministrableProperty> list = new List<AdministrableProperty>();
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_Wcf_MexUrl"), "", typeof(Uri), "WcfMexDocumentUrl", typeof(string), isRequired: true));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_Wcf_MexDiscoveryMode"), "", typeof(MetadataDiscoveryMode), "WcfMexDiscoMode", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_WebService_WsdlAuthenticationMode"), "", typeof(WcfAuthenticationMode), "WsdlFetchAuthenticationMode", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_WebService_WsdlSsoApplicationId"), "", typeof(string), "WsdlFetchSsoApplicationId", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_Wcf_SsoImplementation"), "", typeof(string), "WsdlFetchSsoProviderImplementation", typeof(string), isRequired: false));
			return list;
		}
	}

	public IList<AdministrableProperty> AdministrableLobSystemInstanceProperties
	{
		get
		{
			List<AdministrableProperty> list = new List<AdministrableProperty>();
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_Wcf_AuthenticationMode"), "", typeof(WcfAuthenticationMode), "WcfAuthenticationMode", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_Wcf_EndpointAddress"), "", typeof(Uri), "WcfEndpointAddress", typeof(string), isRequired: true));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_Wcf_ImpersonationLevel"), "", typeof(TokenImpersonationLevel), "WcfImpersonationLevel", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_Wcf_SsoApplicationId"), "", typeof(string), "SsoApplicationId", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_Wcf_SecondarySsoApplicationId"), "", typeof(string), "SecondarySsoApplicationId", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_Wcf_SsoImplementation"), "", typeof(string), "SsoProviderImplementation", typeof(string), isRequired: false));
			return list;
		}
	}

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
		AbstractConnectionManager connectionManager = null;
		Initialize(lobSystemInstance, out connectionManager, out var authenticationMode);
		object obj = lobSystemInstance.CurrentConnection;
		bool flag = obj != null;
		if (!flag)
		{
			try
			{
				obj = connectionManager.GetConnection();
			}
			catch (Microsoft.BusinessData.Runtime.AuthenticationException ex)
			{
				ULS.SendTraceTag(1714843760u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
				throw;
			}
			catch (SecureStoreTargetApplicationNotFoundException ex2)
			{
				ULS.SendTraceTag(2451587u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex2.ToString());
				throw new CannotConnectException(ex2.Message, ex2);
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(1630893178u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex3.ToString());
				throw new CannotConnectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemUtility_cs0"), ex3);
			}
		}
		else
		{
			ULS.SendTraceTag(1630893360u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Reusing open connection");
		}
		WindowsAuthenticator windowsAuthenticator = new WindowsAuthenticator(this);
		WcfConnectionManager wcfConnectionManager = connectionManager as WcfConnectionManager;
		bool shouldDisableIntranetConnections = wcfConnectionManager.ShouldDisableIntranetConnections;
		if (shouldDisableIntranetConnections)
		{
			wcfConnectionManager.DisallowEndpointRedirect();
		}
		try
		{
			if (authenticationMode.Equals(WcfAuthenticationMode.RevertToSelf))
			{
				ULS.SendTraceTag(1630893361u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Executing under revert to self context");
				windowsAuthenticator.ExecuteAfterRevertToSelf(new object[4] { obj, methodInstance, lobSystemInstance, args });
			}
			else
			{
				ULS.SendTraceTag(1630893362u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Executing under normal context");
				Execute(new object[4] { obj, methodInstance, lobSystemInstance, args });
			}
		}
		catch (FormatException ex4)
		{
			ULS.SendTraceTag(1668952168u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Exception getting the Credentials for the user : {0}", ex4);
			connectionManager.RaiseAuthenticationException(ex4);
		}
		catch (System.Security.Authentication.AuthenticationException ex5)
		{
			ULS.SendTraceTag(1668952169u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Exception getting the Credentials for the user : {0}", ex5);
			connectionManager.RaiseAuthenticationException(ex5);
		}
		catch (MessageSecurityException ex6)
		{
			ULS.SendTraceTag(1668952170u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Authentication Exception from WCF Service : {0}", ex6);
			connectionManager.RaiseAuthenticationException(ex6);
		}
		catch (SecurityNegotiationException ex7)
		{
			ULS.SendTraceTag(1702113387u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "SecurityNegotiationException Exception from WCF Service : {0}. This happens if the model is set to use WindowsCredentials and the user has wrong credentials in the secure store.", ex7);
			connectionManager.RaiseAuthenticationException(ex7);
		}
		finally
		{
			if (shouldDisableIntranetConnections)
			{
				wcfConnectionManager.AllowEndpointRedirect();
			}
			if (!flag)
			{
				connectionManager.CloseConnection(obj);
			}
		}
	}

	public object Execute(object[] args)
	{
		object obj = args[0];
		IMethodInstance methodInstance = (IMethodInstance)args[1];
		ILobSystemInstance lobSystemInstance = args[2] as ILobSystemInstance;
		object[] array = (object[])args[3];
		IMethod method = methodInstance.GetMethod();
		string text = method.LobName ?? method.Name;
		MemberInfo[] member = obj.GetType().GetMember(text, BindingFlags.Instance | BindingFlags.Public);
		MethodInfo methodInfo = null;
		IList<Type> list = new List<Type>();
		object[] array2 = null;
		IList<object> list2 = new List<object>(array.Length);
		IParameterCollection parameters = methodInstance.GetMethod().GetParameters();
		int num = 0;
		foreach (IParameter item in parameters)
		{
			if (item.Direction != DirectionType.Return)
			{
				list2.Add(array[num]);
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
		array2 = new object[list2.Count];
		list2.CopyTo(array2, 0);
		if (member.Length > 1)
		{
			Type[] array3 = new Type[list.Count];
			list.CopyTo(array3, 0);
			try
			{
				Type type2 = obj.GetType();
				methodInfo = type2.GetMethod(text, BindingFlags.Instance | BindingFlags.Public, null, array3, null);
			}
			catch (AmbiguousMatchException ex)
			{
				ULS.SendTraceTag(1630893363u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex.ToString());
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemUtility_cs1"), new object[1] { text }), ex, methodInstance.GetMethod(), "Name", ExceptionHelper.Instance);
			}
		}
		else
		{
			if (member.Length != 1)
			{
				ULS.SendTraceTag(1630893364u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Could not find matching method");
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemUtility_cs2"), new object[1] { text }), methodInstance.GetMethod(), "Name", ExceptionHelper.Instance);
			}
			methodInfo = member[0] as MethodInfo;
		}
		ICommunicationObject communicationObject = obj as ICommunicationObject;
		bool flag = false;
		try
		{
			ULS.SendTraceTag(1630893365u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Executing MethodInstance '" + methodInstance.Id + "' representing Web Method '" + text + "'");
			try
			{
				if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium))
				{
					ULS.SendTraceTag(1630893366u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Parameter Signature: " + DumpSignature(methodInstance.GetMethod()));
					ULS.SendTraceTag(1630893367u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Parameter Values: ");
					string[] array4 = DumpParameters(methodInstance.GetMethod(), array2).Split(new char[1] { '\n' }, StringSplitOptions.RemoveEmptyEntries);
					string[] array5 = array4;
					foreach (string output in array5)
					{
						ULS.SendTraceTag(1630893368u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, output);
					}
				}
				webPermission.Assert();
				try
				{
					object obj2 = null;
					IClientChannel channel = RetreiveClientChannel(obj);
					using (new OperationContextScope(channel))
					{
						using HttpHeaderBehavior httpHeaderBehavior = new HttpHeaderBehavior(RetreiveServiceEndpointBinding(obj), methodInstance, lobSystemInstance);
						HttpRequestMessageProperty httpRequestMessageProperty = new HttpRequestMessageProperty();
						httpHeaderBehavior.AddHeaders(httpRequestMessageProperty.Headers);
						OperationContext.Current.OutgoingMessageProperties[HttpRequestMessageProperty.Name] = httpRequestMessageProperty;
						obj2 = methodInfo.Invoke(obj, array2);
					}
					int num2 = 0;
					foreach (IParameter item2 in parameters)
					{
						switch (item2.Direction)
						{
						case DirectionType.In:
						case DirectionType.Out:
						case DirectionType.InOut:
							array[item2.OrdinalNumber] = array2[num2++];
							break;
						case DirectionType.Return:
							array[item2.OrdinalNumber] = obj2;
							break;
						}
					}
					return null;
				}
				finally
				{
					CodeAccessPermission.RevertAssert();
				}
			}
			catch (TargetInvocationException ex2)
			{
				ULS.SendTraceTag(1630893369u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Error while executing Wcf Method: ");
				Exception ex3 = ex2;
				int num3 = 1;
				while (ex3 != null)
				{
					ULS.SendTraceTag(1630893409u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Inner exception " + num3 + ": ");
					ULS.SendTraceTag(1630893410u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, ex3.ToString());
					ex3 = ex3.InnerException;
					num3++;
				}
				if (ex2.InnerException != null && ex2.InnerException is ArgumentException)
				{
					flag = true;
				}
				RaiseRetriableExceptionForQualifyingErrors(ex2.InnerException);
				throw ex2.InnerException;
			}
		}
		catch (ArgumentException inner)
		{
			if (flag)
			{
				throw;
			}
			StringBuilder stringBuilder = new StringBuilder(100);
			stringBuilder.AppendLine(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemUtility_cs1_Part1"));
			try
			{
				stringBuilder.Append(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemUtility_cs1_Part2"));
				ParameterInfo[] parameters2 = methodInfo.GetParameters();
				foreach (ParameterInfo parameterInfo in parameters2)
				{
					stringBuilder.Append(parameterInfo.ParameterType.FullName);
					stringBuilder.Append(", ");
				}
				stringBuilder.AppendLine();
				stringBuilder.Append(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WcfSystemUtility_cs1_Part3"));
				stringBuilder.AppendLine(DumpSignature(methodInstance.GetMethod()));
				stringBuilder.AppendLine("");
				stringBuilder.AppendLine("");
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(1630893411u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex4.Message);
				ULS.SendTraceTag(1630893412u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex4.StackTrace);
			}
			throw new RuntimeException(stringBuilder.ToString(), inner);
		}
		catch (CommunicationObjectFaultedException ex5)
		{
			ULS.SendTraceTag(1630893414u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Fault exception executing : {0}", ex5);
			communicationObject.Abort();
			throw;
		}
		catch (ProtocolException ex6)
		{
			ULS.SendTraceTag(1731227959u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Fault exception executing : {0}", ex6);
			RaiseRetriableExceptionForQualifyingErrors(ex6.InnerException);
			throw;
		}
		catch (CommunicationException ex7)
		{
			ULS.SendTraceTag(1714843761u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "CommunicationException exception executing : {0}", ex7);
			communicationObject.Abort();
			if (ex7.InnerException is QuotaExceededException inner2 && loadController.IsThrottleRuleEnabled(ThrottleScope.Wcf, ThrottleType.Size))
			{
				bool flag2 = false;
				string format = (SPFarm.IsSPO ? Resources.ResourceManager.GetString("ApplicationRegistry_ThrottlingWcfResponseForSPO") : Resources.ResourceManager.GetString("ApplicationRegistry_ThrottlingWcfResponse"));
				throw new ExceededLimitException(string.Format(CultureInfo.InvariantCulture, format, new object[1] { loadController.GetThrottleRuleDefault(ThrottleScope.Wcf, ThrottleType.Size) }), inner2);
			}
			if (ex7 is FaultException ex8)
			{
				throw new RuntimeException(ex8.Message, ex8);
			}
			throw;
		}
		catch (TimeoutException ex9)
		{
			ULS.SendTraceTag(1630893413u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Timeout exception executing : {0}", ex9);
			communicationObject.Abort();
			if (loadController.IsThrottleRuleEnabled(ThrottleScope.Wcf, ThrottleType.Timeout))
			{
				throw new ExceededLimitException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_ThrottlingTimeout"), new object[1] { loadController.GetThrottleRuleDefault(ThrottleScope.Wcf, ThrottleType.Timeout) }), ex9);
			}
			throw;
		}
		catch (Exception ex10)
		{
			ULS.SendTraceTag(1630893415u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "WcfSystemUtility::ExecuteStatic {0}", ex10.ToString());
			ULS.SendTraceTag(1630893416u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Parameter Values used for execution: \n {0}", DumpParameters(methodInstance.GetMethod(), array2));
			throw;
		}
	}

	protected virtual void Initialize(ILobSystemInstance lobSystemInstance, out AbstractConnectionManager connectionManager, out WcfAuthenticationMode authenticationMode)
	{
		INamedPropertyDictionary properties = lobSystemInstance.GetProperties();
		connectionManager = ConnectionManagerFactory.Value.GetConnectionManager(lobSystemInstance) as AbstractConnectionManager;
		authenticationMode = WcfSystemPropertyParser.GetWcfAuthenticationMode(properties, "WcfAuthenticationMode");
		if (!initialized)
		{
			loadController = LoadController.GetLoadController(lobSystemInstance) as LoadController;
			initialized = true;
		}
		ULS.SendTraceTag(1630893423u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Initialized WcfSystemUtility for LobSystemInstance with Id '{0}'.", lobSystemInstance.Id);
		ULS.SendTraceTag(1630893424u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Wcf Service AuthN Mode: {0} ", authenticationMode);
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	public virtual ProxyGenerationResult GenerateProxyAssembly(ILobSystemStruct lobSystemStruct, INamedPropertyDictionary lobSystemProperties)
	{
		if (lobSystemStruct == null)
		{
			throw new ArgumentNullException("lobSystemStruct");
		}
		Type wcfClientBaseType = WcfSystemPropertyParser.GetWcfClientBaseType(lobSystemProperties);
		if (wcfClientBaseType != null)
		{
			ULS.SendTraceTag(1630893417u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Discovering user supplied Proxy assembly");
			ProxyGenerationResult proxyGenerationResult = new ProxyGenerationResult();
			proxyGenerationResult.Assembly = wcfClientBaseType.Assembly;
			return proxyGenerationResult;
		}
		ULS.SendTraceTag(1630893418u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Generating WCF Proxy Assembly in a parallel App Domain");
		int maxMetadataSize = GetMaxMetadataSize();
		ULS.SendTraceTag(2230466u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "MetadataSize is {0}", maxMetadataSize);
		AppDomainSetup setupInformation = AppDomain.CurrentDomain.SetupInformation;
		PermissionSet grantSet = new PermissionSet(PermissionState.Unrestricted);
		Evidence securityInfo = new Evidence(new object[1]
		{
			new Zone(SecurityZone.MyComputer)
		}, new object[0]);
		AppDomain appDomain = AppDomain.CreateDomain(lobSystemStruct.Name, securityInfo, setupInformation, grantSet);
		string username = null;
		string password = null;
		WcfAuthenticationMode wcfAuthenticationMode = WcfSystemPropertyParser.GetWcfAuthenticationMode(lobSystemProperties, "WsdlFetchAuthenticationMode");
		if (wcfAuthenticationMode.Equals(WcfAuthenticationMode.WindowsCredentials) || wcfAuthenticationMode.Equals(WcfAuthenticationMode.Credentials) || wcfAuthenticationMode.Equals(WcfAuthenticationMode.DigestCredentials))
		{
			ILobSystem lobSystem = lobSystemStruct as ILobSystem;
			string appIdentifier = null;
			if (lobSystem != null && BdcClientUtil.IsAppScopedRequestContext(lobSystem.Catalog, out appIdentifier))
			{
				throw new UnauthorizedAccessException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_CredentialsAccessDenied"), new object[3]
				{
					appIdentifier,
					"WsdlFetchAuthenticationMode",
					WcfAuthenticationMode.PassThrough
				}));
			}
			BdcSoapClientProtocolExtension.GetWsdlFetchSsoApplicationCredentials(lobSystemProperties, out username, out password);
		}
		object wcfProxyGenerator = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			wcfProxyGenerator = appDomain.CreateInstanceAndUnwrap(GetType().Assembly.FullName, "Microsoft.SharePoint.BusinessData.SystemSpecific.Wcf.WcfProxyGenerator", ignoreCase: false, BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic, null, null, null, null, null);
		});
		Uri[] uris = WcfSystemPropertyParser.GetUris(lobSystemProperties, "WcfMexDocumentUrl");
		bool useDefaultWebProxy = false;
		string wcfProxyNamespace = WcfSystemPropertyParser.GetWcfProxyNamespace(lobSystemProperties);
		Uri webProxyUri = WcfSystemPropertyParser.GetWebProxyUri(lobSystemProperties, "WebProxyServerConfiguration", out useDefaultWebProxy);
		MetadataDiscoveryMode metadataDiscoveryMode = WcfSystemPropertyParser.GetMetadataDiscoveryMode(lobSystemProperties, "WcfMexDiscoMode");
		WcfSerializerMode wcfSerializerMode = WcfSystemPropertyParser.GetWcfSerializerMode(lobSystemProperties);
		bool flag = WcfSystemPropertyParser.IsIgnoreCertificateErrors(lobSystemProperties);
		bool boolean = WcfSystemPropertyParser.GetBoolean(lobSystemProperties, "ReferenceKnownTypes", defaultValue: false);
		object[] array = null;
		try
		{
			Type type = wcfProxyGenerator.GetType();
			MethodInfo method = type.GetMethod("GenerateProxyAssemblyInfo", BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic);
			object[] parameters = new object[11]
			{
				uris, metadataDiscoveryMode, wcfProxyNamespace, webProxyUri, wcfAuthenticationMode, wcfSerializerMode, boolean, flag, username, password,
				maxMetadataSize
			};
			array = (object[])method.Invoke(wcfProxyGenerator, parameters);
		}
		catch (TargetInvocationException ex)
		{
			ULS.SendTraceTag(1630893419u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Error while generating proxy assembly in parallel AppDomain: ");
			Exception ex2 = ex;
			int num = 1;
			while (ex2 != null)
			{
				ULS.SendTraceTag(1630893420u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Inner exception " + num + ": ");
				ULS.SendTraceTag(1630893421u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, ex2.ToString());
				ex2 = ex2.InnerException;
				num++;
			}
			if (!(ex.InnerException is WebException) && !(ex.InnerException is MessageSecurityException))
			{
				throw ex.InnerException;
			}
			if (!wcfAuthenticationMode.Equals(WcfAuthenticationMode.WindowsCredentials) && !wcfAuthenticationMode.Equals(WcfAuthenticationMode.Credentials))
			{
				throw ex.InnerException;
			}
			ISecureStoreProvider ssoProvider = LobSystemInstancePropertyParser.GetSsoProvider(lobSystemProperties, "WsdlFetchSsoProviderImplementation");
			string ssoApplicationId = LobSystemInstancePropertyParser.GetSsoApplicationId(lobSystemProperties, "WsdlFetchSsoApplicationId");
			AbstractConnectionManager.RaiseAuthenticationException(ex.InnerException, ssoProvider, ssoApplicationId);
		}
		byte[] compiledBytes = (byte[])array[0];
		string text = (string)array[1];
		ThreadPool.QueueUserWorkItem(delegate(object o)
		{
			object[] array2 = o as object[];
			AppDomain domain = array2[0] as AppDomain;
			string assemblyLocation = array2[1] as string;
			for (int i = 0; i < 5; i++)
			{
				try
				{
					AppDomain.Unload(domain);
					ULS.SendTraceTag(8765456u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Unloaded appDomain in loop {0}.", i);
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(8765457u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Cannot unload appDomain in loop {0}: {1}", i, ex3);
					Thread.Sleep(2000);
					continue;
				}
				break;
			}
			for (int j = 0; j < 5; j++)
			{
				try
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						File.Delete(assemblyLocation);
					});
					break;
				}
				catch (IOException ex4)
				{
					ULS.SendTraceTag(1976078u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Unable to delete the generated proxy assembly on filesystem. Ignoring error and proceeding. Exception: " + ex4.ToString());
				}
				catch (Exception ex5)
				{
					ULS.SendTraceTag(8765458u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Cannot delete file {0}; Exception: ", assemblyLocation, ex5);
				}
				Thread.Sleep(2000);
			}
		}, new object[2] { appDomain, text });
		ULS.SendTraceTag(1630893422u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Scheduled Unloading App Domain and deleting(trying) generated proxy assembly on filesystem in another thread");
		ProxyGenerationResult proxyGenerationResult2 = new ProxyGenerationResult();
		proxyGenerationResult2.CompiledBytes = compiledBytes;
		proxyGenerationResult2.SourceCode = (string)array[2];
		return proxyGenerationResult2;
	}

	internal static int GetMaxMetadataSize()
	{
		int value = 0;
		if (SPServiceContext.Current != null)
		{
			SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(SPServiceContext.Current);
			if (!settings.TryGetAdminProperty("MaxMetadataSize", out value))
			{
				string text = (string)SPFarm.Local.Properties[ThrottleType.MetadataSize.ToString()];
				if (!string.IsNullOrEmpty(text) && !int.TryParse(text, out value))
				{
					value = int.MaxValue;
				}
			}
		}
		return value;
	}

	private static IClientChannel RetreiveClientChannel(object clientBase)
	{
		Type type = clientBase.GetType();
		PropertyInfo property = type.GetProperty("InnerChannel");
		return property.GetValue(clientBase, null) as IClientChannel;
	}

	private static Binding RetreiveServiceEndpointBinding(object clientBase)
	{
		Type type = clientBase.GetType();
		PropertyInfo property = type.GetProperty("Endpoint");
		ServiceEndpoint serviceEndpoint = property.GetValue(clientBase, null) as ServiceEndpoint;
		return serviceEndpoint.Binding;
	}

	internal static void RaiseRetriableExceptionForQualifyingErrors(Exception exception)
	{
		if (exception is WebException { Response: HttpWebResponse response } ex && (response.StatusCode == HttpStatusCode.RequestTimeout || response.StatusCode == HttpStatusCode.GatewayTimeout))
		{
			RuntimeException ex2 = new RuntimeException(ex.Message, ex);
			ex2.IsRetriable = true;
			throw ex2;
		}
		if (exception is FaultException { Code: not null } ex3 && ex3.Code.SubCode != null && ex3.Code.SubCode.Name.Equals("RetriableFault", StringComparison.OrdinalIgnoreCase))
		{
			RuntimeException ex4 = new RuntimeException(ex3.Message, ex3);
			ex4.IsRetriable = true;
			throw ex4;
		}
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
			Uri uri = new Uri((string)lobSystemInstance.GetProperties()["WcfEndpointAddress"]);
			return uri.Host;
		}
		catch (UriFormatException ex)
		{
			ULS.SendTraceTag(843907u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Invalid LobsystemInstance name. The exception message is {0}", ex.Message);
			throw;
		}
	}
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Security.Policy;
using System.Text;
using System.Web.Services.Protocols;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.BusinessData.SystemSpecific;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.WebService;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal class WebServiceSystemUtility : AbstractSystemUtility, IAuthenticatedWork, ISystemProxyGenerator, ISystemPropertyValidator, IAdministrableSystem
{
	private class HeaderFieldValuePair
	{
		private string field;

		private SecureString value;

		public string Field => field;

		public SecureString Value => value;

		public HeaderFieldValuePair(string field, SecureString value)
		{
			this.field = field;
			this.value = value;
		}
	}

	private static WebPermission webPermission;

	private static SecurityPermission securityPermission;

	private static FileIOPermission filePermission;

	private static PermissionSet exceptionReadingPerms;

	private WindowsAuthenticator windowsAuthenticator;

	private HttpAuthenticationMode authenticationMode;

	private IConnectionManager connectionManager;

	private bool initialized;

	public override ITypeReflector DefaultTypeReflector => WebServiceTypeReflector.Instance;

	public IList<AdministrableProperty> AdministrableLobSystemProperties
	{
		get
		{
			List<AdministrableProperty> list = new List<AdministrableProperty>();
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_WebService_WsdlUrl"), "", typeof(Uri), "WsdlFetchUrl", typeof(string), isRequired: true));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_WebService_WsdlAuthenticationMode"), "", typeof(HttpAuthenticationMode), "WsdlFetchAuthenticationMode", typeof(string), isRequired: true));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_WebService_WsdlSsoApplicationId"), "", typeof(string), "WsdlFetchSsoApplicationId", typeof(string), isRequired: false));
			return list;
		}
	}

	public IList<AdministrableProperty> AdministrableLobSystemInstanceProperties
	{
		get
		{
			List<AdministrableProperty> list = new List<AdministrableProperty>();
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_WebService_AuthenticationMode"), "", typeof(HttpAuthenticationMode), "WebServiceAuthenticationMode", typeof(string), isRequired: true));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_WebService_WebServiceUrl"), "", typeof(Uri), "WebServiceUrlOverride", typeof(string), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_WebService_ProxyTimeout"), "", typeof(int), "WebServiceProxyTimeout", typeof(int), isRequired: false));
			list.Add(new AdministrableProperty(Resources.ResourceManager.GetString("ApplicationRegistry_AdministrablePropertyName_WebService_SsoApplicationId"), "", typeof(string), "WebServiceSsoApplicationId", typeof(string), isRequired: false));
			return list;
		}
	}

	static WebServiceSystemUtility()
	{
		webPermission = new WebPermission(PermissionState.Unrestricted);
		securityPermission = new SecurityPermission(SecurityPermissionFlag.ControlPrincipal);
		filePermission = new FileIOPermission(PermissionState.Unrestricted);
		exceptionReadingPerms = new PermissionSet(PermissionState.None);
		exceptionReadingPerms.AddPermission(filePermission);
		exceptionReadingPerms.AddPermission(securityPermission);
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
		if (!initialized)
		{
			Initialize(lobSystemInstance);
		}
		object obj = lobSystemInstance.CurrentConnection;
		bool flag = obj != null;
		if (!flag)
		{
			try
			{
				obj = connectionManager.GetConnection();
				ULS.SendTraceTag(1667315767u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Obtained connection from connection manager");
			}
			catch (Exception inner)
			{
				throw new CannotConnectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemUtility_cs0"), inner);
			}
		}
		else
		{
			if (!obj.GetType().IsSubclassOf(typeof(HttpWebClientProtocol)))
			{
				throw new CannotConnectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemUtility_cs3"), new object[2]
				{
					obj.GetType().Name,
					typeof(HttpWebClientProtocol).Name
				}));
			}
			ULS.SendTraceTag(1667315768u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Reusing open connection");
		}
		AddHeader(obj, methodInstance, lobSystemInstance);
		try
		{
			if (authenticationMode.Equals(HttpAuthenticationMode.RevertToSelf))
			{
				windowsAuthenticator.ExecuteAfterRevertToSelf(new object[3] { obj, methodInstance, args });
			}
			else
			{
				Execute(new object[3] { obj, methodInstance, args });
			}
		}
		finally
		{
			if (obj is BdcSoapHttpClientProtocol bdcSoapHttpClientProtocol)
			{
				foreach (SecureString value in bdcSoapHttpClientProtocol.BdcHttpCustomHeaderCollection.Values)
				{
					value?.Dispose();
				}
				bdcSoapHttpClientProtocol.BdcHttpCustomHeaderCollection.Clear();
			}
			if (!flag)
			{
				connectionManager.CloseConnection(obj);
			}
		}
	}

	public object Execute(object[] args)
	{
		HttpWebClientProtocol httpWebClientProtocol = args[0] as HttpWebClientProtocol;
		IMethodInstance methodInstance = args[1] as IMethodInstance;
		object[] array = args[2] as object[];
		IMethod method = methodInstance.GetMethod();
		string text = ((method.LobName != null) ? method.LobName : method.Name);
		MemberInfo[] member = httpWebClientProtocol.GetType().GetMember(text, BindingFlags.Instance | BindingFlags.Public);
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
		if (member.Length <= 1)
		{
			methodInfo = ((member.Length != 1) ? null : (member[0] as MethodInfo));
		}
		else
		{
			Type[] array3 = new Type[list.Count];
			list.CopyTo(array3, 0);
			try
			{
				methodInfo = httpWebClientProtocol.GetType().GetMethod(text, BindingFlags.Instance | BindingFlags.Public, null, array3, null);
			}
			catch (AmbiguousMatchException ex)
			{
				SendExecutionExceptionEvent(methodInfo.Name, httpWebClientProtocol, ex);
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemUtility_cs1"), new object[1] { text }), ex, methodInstance.GetMethod(), "Name", ExceptionHelper.Instance);
			}
		}
		if (methodInfo == null)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemUtility_cs2"), new object[1] { text }), methodInstance.GetMethod(), "Name", ExceptionHelper.Instance);
		}
		bool flag = false;
		try
		{
			ULS.SendTraceTag(1667315769u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Executing MethodInstance '" + methodInstance.Id + "' representing Web Method '" + text + "'");
			try
			{
				ULS.SendTraceTag(1667315809u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Parameter Signature: " + DumpSignature(methodInstance.GetMethod()));
				ULS.SendTraceTag(1667315810u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Parameter Values: ");
				string[] array4 = DumpParameters(methodInstance.GetMethod(), array2).Split(new char[1] { '\n' }, StringSplitOptions.RemoveEmptyEntries);
				string[] array5 = array4;
				foreach (string output in array5)
				{
					ULS.SendTraceTag(1667315811u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, output);
				}
				webPermission.Assert();
				try
				{
					object obj = methodInfo.Invoke(httpWebClientProtocol, array2);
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
							array[item2.OrdinalNumber] = obj;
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
				ULS.SendTraceTag(1667315812u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Error while executing WebMethod: ");
				Exception ex3 = ex2;
				int num3 = 1;
				while (ex3 != null)
				{
					ULS.SendTraceTag(1667315813u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Inner exception " + num3 + ": ");
					exceptionReadingPerms.Assert();
					try
					{
						ULS.SendTraceTag(1667315814u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex3.ToString());
					}
					finally
					{
						CodeAccessPermission.RevertAssert();
					}
					ex3 = ex3.InnerException;
					num3++;
				}
				if (ex2.InnerException != null && ex2.InnerException is ArgumentException)
				{
					flag = true;
				}
				throw ex2.InnerException;
			}
		}
		catch (ArgumentException e)
		{
			if (flag)
			{
				throw;
			}
			SendExecutionExceptionEvent(methodInfo.Name, httpWebClientProtocol, e);
			StringBuilder stringBuilder = new StringBuilder(100);
			stringBuilder.AppendLine(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemUtility_cs4_Part1"));
			try
			{
				stringBuilder.Append(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemUtility_cs4_Part2"));
				ParameterInfo[] parameters2 = methodInfo.GetParameters();
				foreach (ParameterInfo parameterInfo in parameters2)
				{
					stringBuilder.Append(parameterInfo.ParameterType.FullName);
					stringBuilder.Append(", ");
				}
				stringBuilder.AppendLine();
				stringBuilder.Append(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemUtility_cs4_Part2"));
				stringBuilder.AppendLine(DumpSignature(methodInstance.GetMethod()));
				stringBuilder.AppendLine("");
				stringBuilder.AppendLine("");
				ULS.SendTraceTag(1668311865u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, stringBuilder.ToString());
			}
			catch (Exception ex4)
			{
				exceptionReadingPerms.Assert();
				try
				{
					ULS.SendTraceTag(1667315815u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex4.Message);
					ULS.SendTraceTag(1667315816u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex4.StackTrace);
				}
				finally
				{
					CodeAccessPermission.RevertAssert();
				}
			}
			throw;
		}
		catch (WebException)
		{
			throw;
		}
		catch (Exception ex6)
		{
			SendExecutionExceptionEvent(methodInfo.Name, httpWebClientProtocol, ex6);
			try
			{
				ULS.SendTraceTag(1667315817u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "WebServiceSystemUtility::ExecuteStatic " + ex6.ToString());
				ULS.SendTraceTag(1667315818u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Parameter Values used for execution: \n" + DumpParameters(methodInstance.GetMethod(), array2));
			}
			catch (Exception ex7)
			{
				ULS.SendTraceTag(1668312112u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex7.Message);
				ULS.SendTraceTag(1668312113u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex7.StackTrace);
			}
			throw;
		}
	}

	protected virtual void Initialize(ILobSystemInstance lobSystemInstance)
	{
		INamedPropertyDictionary properties = lobSystemInstance.GetProperties();
		windowsAuthenticator = new WindowsAuthenticator(this);
		connectionManager = ConnectionManagerFactory.Value.GetConnectionManager(lobSystemInstance);
		authenticationMode = WebServiceSystemPropertyParser.GetHttpAuthenticationMode(properties, "WebServiceAuthenticationMode");
		ULS.SendTraceTag(1667315819u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Initialized WebServiceSystemUtility for LobSystemInstance with Id '" + lobSystemInstance.Id + "'");
		ULS.SendTraceTag(1667315820u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Web Service AuthN Mode: " + authenticationMode);
	}

	private void SendExecutionExceptionEvent(string methodName, HttpWebClientProtocol webServiceProxy, Exception e)
	{
	}

	private void AddHeader(object webServiceProxy, IMethodInstance methodInstance, ILobSystemInstance lobSystemInstance)
	{
		string httpHeaderUserName = null;
		string httpHeaderPasswordName = null;
		string soapHeaderUserName = null;
		string soapHeaderUserNameFieldName = null;
		string soapHeaderPasswordName = null;
		string soapHeaderPasswordNameFieldName = null;
		bool flag = false;
		bool flag2 = false;
		INamedPropertyDictionary properties = methodInstance.GetMethod().GetProperties();
		if (properties != null)
		{
			if (properties.ContainsKey("HttpHeaderUserName"))
			{
				httpHeaderUserName = properties["HttpHeaderUserName"] as string;
				flag = true;
			}
			if (properties.ContainsKey("HttpHeaderPassword"))
			{
				httpHeaderPasswordName = properties["HttpHeaderPassword"] as string;
				flag = true;
			}
			if (properties.ContainsKey("SoapHeaderUserNameMemberName") && properties.ContainsKey("SoapHeaderUserNameMemberFieldName"))
			{
				soapHeaderUserName = properties["SoapHeaderUserNameMemberName"] as string;
				soapHeaderUserNameFieldName = properties["SoapHeaderUserNameMemberFieldName"] as string;
				flag2 = true;
			}
			if (properties.ContainsKey("SoapHeaderPasswordMemberName") && properties.ContainsKey("SoapHeaderPasswordMemberFieldName"))
			{
				soapHeaderPasswordName = properties["SoapHeaderPasswordMemberName"] as string;
				soapHeaderPasswordNameFieldName = properties["SoapHeaderPasswordMemberFieldName"] as string;
				flag2 = true;
			}
		}
		if (flag || flag2)
		{
			BdcSoapClientProtocolExtension.GetSecondarySsoApplicationCredentials(lobSystemInstance.GetProperties(), out var secureUserName, out var securePassword);
			if (flag)
			{
				SetHttpHeaders(webServiceProxy, httpHeaderUserName, secureUserName, httpHeaderPasswordName, securePassword);
			}
			if (flag2)
			{
				SetSoapHeaders(methodInstance, webServiceProxy, soapHeaderUserName, soapHeaderUserNameFieldName, secureUserName, soapHeaderPasswordName, soapHeaderPasswordNameFieldName, securePassword);
			}
			if (!flag)
			{
				secureUserName?.Dispose();
				securePassword?.Dispose();
			}
		}
	}

	private static void SetHttpHeaders(object webServiceProxy, string httpHeaderUserName, SecureString username, string httpHeaderPasswordName, SecureString password)
	{
		if (!(webServiceProxy is BdcSoapHttpClientProtocol bdcSoapHttpClientProtocol))
		{
			return;
		}
		if (!string.IsNullOrEmpty(httpHeaderUserName))
		{
			if (username == null)
			{
				throw new FormatException(Resources.ResourceManager.GetString("ApplicationRegistry_DbConnectionManager_SsoUsernameOrPwdNull"));
			}
			bdcSoapHttpClientProtocol.BdcHttpCustomHeaderCollection.Add(httpHeaderUserName, username);
		}
		if (!string.IsNullOrEmpty(httpHeaderPasswordName))
		{
			if (password == null)
			{
				throw new FormatException(Resources.ResourceManager.GetString("ApplicationRegistry_DbConnectionManager_SsoUsernameOrPwdNull"));
			}
			bdcSoapHttpClientProtocol.BdcHttpCustomHeaderCollection.Add(httpHeaderPasswordName, password);
		}
	}

	private void SetSoapHeaders(IMethodInstance methodInstance, object proxy, string soapHeaderUserName, string soapHeaderUserNameFieldName, SecureString username, string soapHeaderPasswordName, string soapHeaderPasswordNameFieldName, SecureString password)
	{
		if (methodInstance == null)
		{
			throw new ArgumentNullException("methodInstance");
		}
		if (proxy == null)
		{
			throw new ArgumentNullException("proxy");
		}
		if (!string.IsNullOrEmpty(soapHeaderUserName) && !string.IsNullOrEmpty(soapHeaderUserNameFieldName) && username == null)
		{
			throw new FormatException(Resources.ResourceManager.GetString("ApplicationRegistry_DbConnectionManager_SsoUsernameOrPwdNull"));
		}
		if (!string.IsNullOrEmpty(soapHeaderPasswordName) && !string.IsNullOrEmpty(soapHeaderPasswordNameFieldName) && password == null)
		{
			throw new FormatException(Resources.ResourceManager.GetString("ApplicationRegistry_DbConnectionManager_SsoUsernameOrPwdNull"));
		}
		MethodInfo methodInfo = GetMethodInfo(methodInstance, proxy);
		if (!(methodInfo.GetCustomAttributes(typeof(SoapHeaderAttribute), inherit: true) is SoapHeaderAttribute[] array) || array.Length == 0)
		{
			if (username != null)
			{
				throw new InvalidMetadataPropertyException("SoapHeaderUserNameMemberName", methodInfo.Name, methodInfo.GetType(), ExceptionHelper.Instance);
			}
			throw new InvalidMetadataPropertyException("SoapHeaderPasswordMemberName", methodInfo.Name, methodInfo.GetType(), ExceptionHelper.Instance);
		}
		bool flag = false;
		bool flag2 = false;
		List<HeaderFieldValuePair> list = new List<HeaderFieldValuePair>();
		SoapHeaderAttribute[] array2 = array;
		foreach (SoapHeaderAttribute soapHeaderAttribute in array2)
		{
			if (soapHeaderAttribute.MemberName != null)
			{
				if (soapHeaderUserName != null && string.CompareOrdinal(soapHeaderAttribute.MemberName, soapHeaderUserName) == 0 && !string.IsNullOrEmpty(soapHeaderUserNameFieldName))
				{
					list.Add(new HeaderFieldValuePair(soapHeaderUserNameFieldName, username));
					flag = true;
				}
				if (soapHeaderPasswordName != null && string.CompareOrdinal(soapHeaderAttribute.MemberName, soapHeaderPasswordName) == 0 && !string.IsNullOrEmpty(soapHeaderPasswordNameFieldName))
				{
					list.Add(new HeaderFieldValuePair(soapHeaderPasswordNameFieldName, password));
					flag2 = true;
				}
				if (list.Count > 0)
				{
					FieldInfo field = proxy.GetType().GetField(soapHeaderAttribute.MemberName);
					if (!(field != null))
					{
						throw new InvalidMetadataPropertyException(soapHeaderAttribute.MemberName, methodInfo.Name, methodInfo.GetType(), ExceptionHelper.Instance);
					}
					object obj = field.GetValue(proxy);
					if (obj == null)
					{
						Type fieldType = field.FieldType;
						obj = Activator.CreateInstance(fieldType);
					}
					foreach (HeaderFieldValuePair item in list)
					{
						FieldInfo field2 = obj.GetType().GetField(item.Field);
						if (field2 != null && field2.FieldType == typeof(string))
						{
							string text = null;
							IntPtr ptr = IntPtr.Zero;
							try
							{
								ptr = Marshal.SecureStringToBSTR(item.Value);
								text = Marshal.PtrToStringBSTR(ptr);
							}
							finally
							{
								Marshal.FreeBSTR(ptr);
							}
							if (text != null)
							{
								field2.SetValue(obj, text);
								field.SetValue(proxy, obj);
								continue;
							}
							throw new FormatException(Resources.ResourceManager.GetString("ApplicationRegistry_DbConnectionManager_SsoUsernameOrPwdNull"));
						}
						throw new InvalidMetadataPropertyException(item.Field, methodInfo.Name, methodInfo.GetType(), ExceptionHelper.Instance);
					}
				}
			}
			list.Clear();
		}
		if (soapHeaderUserName != null && !flag)
		{
			throw new InvalidMetadataPropertyException("SoapHeaderUserNameMemberName", methodInfo.Name, methodInfo.GetType(), ExceptionHelper.Instance);
		}
		if (soapHeaderPasswordName != null && !flag2)
		{
			throw new InvalidMetadataPropertyException("SoapHeaderPasswordMemberName", methodInfo.Name, methodInfo.GetType(), ExceptionHelper.Instance);
		}
	}

	private MethodInfo GetMethodInfo(IMethodInstance methodInstance, object proxy)
	{
		MethodInfo methodInfo = null;
		string lobName = methodInstance.GetMethod().LobName;
		MemberInfo[] member = proxy.GetType().GetMember(lobName, BindingFlags.Instance | BindingFlags.Public);
		if (member != null && member.Length > 1)
		{
			IMethod method = methodInstance.GetMethod();
			IList<Type> list = new List<Type>();
			foreach (IParameter parameter in method.GetParameters())
			{
				if (parameter.Direction != DirectionType.Return)
				{
					list.Add(parameter.TypeReflector.ResolveDotNetType(parameter.GetRootTypeDescriptor().TypeName, method.GetDataClass().GetLobSystem()));
				}
			}
			Type[] array = new Type[list.Count];
			list.CopyTo(array, 0);
			try
			{
				return proxy.GetType().GetMethod(lobName, BindingFlags.Instance | BindingFlags.Public, null, array, null);
			}
			catch (AmbiguousMatchException ex)
			{
				SendExecutionExceptionEvent(lobName, (HttpWebClientProtocol)proxy, ex);
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemUtility_cs1"), new object[1] { lobName }), ex, methodInstance.GetMethod(), "Name", ExceptionHelper.Instance);
			}
		}
		if (member != null && member.Length == 1)
		{
			return member[0] as MethodInfo;
		}
		throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_WebServiceSystemUtility_cs1"), new object[1] { lobName }), methodInstance.GetMethod(), "Name", ExceptionHelper.Instance);
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	public virtual ProxyGenerationResult GenerateProxyAssembly(ILobSystemStruct lobSystemStruct, INamedPropertyDictionary lobSystemProperties)
	{
		Type webServiceProxyType = WebServiceSystemPropertyParser.GetWebServiceProxyType(lobSystemProperties);
		if (webServiceProxyType != null)
		{
			ULS.SendTraceTag(1667315821u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Discovering user supplied Proxy assembly");
			ProxyGenerationResult proxyGenerationResult = new ProxyGenerationResult();
			proxyGenerationResult.Assembly = webServiceProxyType.Assembly;
			return proxyGenerationResult;
		}
		ULS.SendTraceTag(1667315822u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Generating Web Service Proxy Assembly in a parallel App Domain");
		AppDomainSetup setupInformation = AppDomain.CurrentDomain.SetupInformation;
		PermissionSet grantSet = new PermissionSet(PermissionState.Unrestricted);
		AppDomain appDomain = AppDomain.CreateDomain(lobSystemStruct.Name, new Evidence(new object[1]
		{
			new Zone(SecurityZone.MyComputer)
		}, new object[0]), setupInformation, grantSet);
		string username = null;
		string password = null;
		HttpAuthenticationMode httpAuthenticationMode = WebServiceSystemPropertyParser.GetHttpAuthenticationMode(lobSystemProperties, "WsdlFetchAuthenticationMode");
		if (httpAuthenticationMode.Equals(HttpAuthenticationMode.WindowsCredentials) || httpAuthenticationMode.Equals(HttpAuthenticationMode.Credentials))
		{
			BdcSoapClientProtocolExtension.GetWsdlFetchSsoApplicationCredentials(lobSystemProperties, out username, out password);
		}
		object dynamicProxyGenerator = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			dynamicProxyGenerator = appDomain.CreateInstanceAndUnwrap(GetType().Assembly.FullName, "Microsoft.SharePoint.BusinessData.SystemSpecific.WebService.DynamicProxyGenerator", ignoreCase: false, BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic, null, null, null, null, null);
		});
		Uri uri = WebServiceSystemPropertyParser.GetUri(lobSystemProperties, "WsdlFetchUrl");
		string webServiceProxyNamespace = WebServiceSystemPropertyParser.GetWebServiceProxyNamespace(lobSystemProperties);
		string webServiceProxyProtocol = WebServiceSystemPropertyParser.GetWebServiceProxyProtocol(lobSystemProperties);
		WebProxy webProxy = WebServiceSystemPropertyParser.GetWebProxy(lobSystemProperties);
		object[] array = null;
		try
		{
			array = (object[])dynamicProxyGenerator.GetType().GetMethod("GenerateProxyAssemblyInfo", BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic).Invoke(dynamicProxyGenerator, new object[8] { uri, webServiceProxyNamespace, webServiceProxyProtocol, webProxy, null, httpAuthenticationMode, username, password });
		}
		catch (TargetInvocationException ex)
		{
			ULS.SendTraceTag(1667315823u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Error while generating proxy assembly in parallel AppDomain: ");
			Exception ex2 = ex;
			int num = 1;
			while (ex2 != null)
			{
				ULS.SendTraceTag(1667315824u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Inner exception " + num + ": ");
				ULS.SendTraceTag(1667315825u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, ex2.ToString());
				ex2 = ex2.InnerException;
				num++;
			}
			throw ex.InnerException;
		}
		ProxyGenerationResult proxyGenerationResult2 = new ProxyGenerationResult();
		proxyGenerationResult2.CompiledBytes = (byte[])array[0];
		proxyGenerationResult2.SourceCode = (string)array[2];
		string proxyAssemblyLocation = (string)array[1];
		AppDomain.Unload(appDomain);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			File.Delete(proxyAssemblyLocation);
		});
		ULS.SendTraceTag(1667315826u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Unloaded App Domain and deleted generated proxy assembly on filesystem");
		return proxyGenerationResult2;
	}

	public void ValidateLobSystemProperty(string name, ref object rawValue, string metadataObjectName, Type metadataObjectType)
	{
		if (name.Equals("WsdlFetchAuthenticationMode"))
		{
			if (rawValue is HttpAuthenticationMode)
			{
				rawValue = rawValue.ToString();
			}
			if (!(rawValue is string text) || !Enum.IsDefined(typeof(HttpAuthenticationMode), text.Trim()))
			{
				throw new InvalidMetadataPropertyException(name, metadataObjectName, metadataObjectType, ExceptionHelper.Instance);
			}
		}
	}

	public void ValidateLobSystemInstanceProperty(string name, ref object rawValue, string metadataObjectName, Type metadataObjectType)
	{
		if (name.Equals("WebServiceAuthenticationMode"))
		{
			if (rawValue is HttpAuthenticationMode)
			{
				rawValue = rawValue.ToString();
			}
			if (!(rawValue is string text) || !Enum.IsDefined(typeof(HttpAuthenticationMode), text.Trim()))
			{
				throw new InvalidMetadataPropertyException(name, metadataObjectName, metadataObjectType, ExceptionHelper.Instance);
			}
		}
	}

	internal override string GetLobServerName(ILobSystemInstance lobSystemInstance)
	{
		throw new NotImplementedException();
	}
}

using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Authentication;
using System.Text;
using System.Web;
using System.Xml;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.OData;

internal sealed class ODataServiceProxy
{
	private ILobSystemInstance lobSystemInstance;

	private ODataConnectionManager connectionManager;

	private bool connectionExplicitlyManaged;

	public ODataServiceProxy(ILobSystemInstance lsi)
	{
		lobSystemInstance = lsi;
		connectionManager = (ODataConnectionManager)ConnectionManagerFactory.Value.GetConnectionManager(lobSystemInstance);
	}

	public object Execute(IMethodInstance methodInstance, IParameterCollection methodInputParameters, object[] methodInputArgs, IParameter parameterWithDirectionReturn)
	{
		ULS.SendTraceTag(84172u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataSystemProxy::Execute called");
		if (methodInstance == null)
		{
			throw new ArgumentNullException("methodInstance");
		}
		MethodInstanceType methodInstanceType = methodInstance.MethodInstanceType;
		using (new SPMonitoredScope(true, "ODataServiceProxy.Execute - Executing OData Service for BDC Stereotype : " + methodInstanceType, TraceSeverity.Verbose, new SPExecutionTimeCounter(1000u)))
		{
			SPCertificateValidator.SetServicePointManagerCertificateValidationPolicy();
			ODataConnection odataConnection = OpenConnection();
			object obj = null;
			try
			{
				obj = InvokeODataService(odataConnection, methodInstance, methodInputParameters, methodInputArgs, parameterWithDirectionReturn);
			}
			catch (HybridSsoAuthenticationException ex)
			{
				ULS.SendTraceTag(1942609u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Exception getting the Credentials for the user from On-Premises Secure store");
				ULS.SendTraceTag(1942610u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Exception : {0}", ex);
				throw;
			}
			catch (System.Security.Authentication.AuthenticationException ex2)
			{
				ULS.SendTraceTag(304514u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Exception getting the Credentials for the user : {0}", ex2);
				connectionManager.RaiseAuthenticationException(ex2);
			}
			finally
			{
				CloseConnection(odataConnection, obj?.GetType());
			}
			return obj;
		}
	}

	private ODataConnection OpenConnection()
	{
		ULS.SendTraceTag(84173u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataSystemProxy::Opening a new OData Connection");
		ODataConnection oDataConnection = lobSystemInstance.CurrentConnection as ODataConnection;
		connectionExplicitlyManaged = oDataConnection != null;
		if (!connectionExplicitlyManaged)
		{
			try
			{
				oDataConnection = (ODataConnection)connectionManager.GetConnection();
				ULS.SendTraceTag(84174u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Obtained connection from connection manager");
			}
			catch (SsoAuthenticationException ex)
			{
				ULS.SendTraceTag(264349u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
				throw;
			}
			catch (HybridSsoAuthenticationException ex2)
			{
				ULS.SendTraceTag(1942611u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex2.ToString());
				throw;
			}
			catch (System.Security.Authentication.AuthenticationException ex3)
			{
				ULS.SendTraceTag(264350u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex3.ToString());
				throw;
			}
			catch (CannotConnectException ex4)
			{
				ULS.SendTraceTag(2101508u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex4.ToString());
				throw;
			}
			catch (InvalidMetadataPropertyException ex5)
			{
				ULS.SendTraceTag(2220170u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex5.ToString());
				throw;
			}
			catch (Exception ex6)
			{
				ULS.SendTraceTag(2101509u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex6.ToString());
				string message = string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemUtility_cs0"), new object[1] { ex6.Message });
				throw new CannotConnectException(message, ex6);
			}
		}
		else
		{
			Type typeFromHandle = typeof(ODataConnection);
			if (!typeFromHandle.IsInstanceOfType(oDataConnection))
			{
				throw new CannotConnectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemUtility_cs3"), new object[2]
				{
					oDataConnection.GetType().Name,
					typeof(ODataConnection).Name
				}));
			}
			ULS.SendTraceTag(84175u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Reusing open connection");
		}
		return oDataConnection;
	}

	private void CloseConnection(ODataConnection odataConnection, Type returnType)
	{
		ULS.SendTraceTag(84176u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "ODataSystemProxy::Closing OData Connection");
		if (odataConnection == null)
		{
			throw new ArgumentNullException("odataConnection");
		}
		bool flag = returnType == null;
		if (returnType != null)
		{
			flag = !returnType.IsAssignableFrom(typeof(ODataFeedReader)) && !returnType.IsAssignableFrom(typeof(ODataStreamingAdapterObject));
		}
		if (!connectionExplicitlyManaged && flag)
		{
			connectionManager.CloseConnection(odataConnection);
			ULS.SendTraceTag(84177u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "Closed OData Connection");
		}
	}

	private object InvokeODataService(ODataConnection odataConnection, IMethodInstance methodInstance, IParameterCollection methodInputParameters, object[] methodInputArgs, IParameter parameterWithDirectionReturn)
	{
		object result = null;
		MethodInstanceType methodInstanceType = methodInstance.MethodInstanceType;
		string text = string.Empty;
		bool encodeRequest = false;
		bool setupParameters = true;
		bool flag = false;
		PayloadKind payloadType = PayloadKind.Void;
		IMethod method = methodInstance.GetMethod();
		string text2 = ODataMethodPropertyParser.GetODataFormat(method);
		if (string.IsNullOrWhiteSpace(text2))
		{
			text2 = ODataSystemPropertyParser.GetODataFormat(lobSystemInstance.GetProperties());
		}
		ULS.SendTraceTag(84178u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "ODataSystemProxy::InvokeODataService for BDC Stereotype : {0}", methodInstanceType.ToString());
		switch (methodInstanceType)
		{
		case MethodInstanceType.Creator:
			text = "POST";
			encodeRequest = true;
			setupParameters = false;
			text2 = (string.IsNullOrEmpty(text2) ? "application/atom+xml" : text2);
			payloadType = PayloadKind.Entry;
			break;
		case MethodInstanceType.Updater:
			text = ODataMethodPropertyParser.GetHttpMethod(method, new string[2] { "PUT", "MERGE" }, "PUT");
			encodeRequest = true;
			text2 = (string.IsNullOrEmpty(text2) ? "application/atom+xml" : text2);
			payloadType = PayloadKind.Void;
			break;
		case MethodInstanceType.Deleter:
			text = "DELETE";
			payloadType = PayloadKind.Void;
			break;
		case MethodInstanceType.StreamAccessor:
			text = "GET";
			text2 = (string.IsNullOrEmpty(text2) ? "application/atom+xml" : text2);
			payloadType = PayloadKind.Stream;
			break;
		case MethodInstanceType.SpecificFinder:
			text = "GET";
			text2 = (string.IsNullOrEmpty(text2) ? "application/atom+xml" : text2);
			payloadType = PayloadKind.Entry;
			break;
		case MethodInstanceType.Finder:
			text = "GET";
			text2 = (string.IsNullOrEmpty(text2) ? "application/atom+xml" : text2);
			payloadType = ODataMethodPropertyParser.GetPayloadKind(method, PayloadKind.Feed, new string[2]
			{
				PayloadKind.Feed.ToString(),
				PayloadKind.Collection.ToString()
			});
			break;
		case MethodInstanceType.AssociationNavigator:
			text = "GET";
			text2 = (string.IsNullOrEmpty(text2) ? "application/atom+xml" : text2);
			payloadType = GetAssociationPayloadKind(parameterWithDirectionReturn);
			break;
		case MethodInstanceType.IdEnumerator:
			text = "GET";
			text2 = (string.IsNullOrEmpty(text2) ? "application/atom+xml" : text2);
			payloadType = ODataMethodPropertyParser.GetPayloadKind(method, PayloadKind.Feed, new string[2]
			{
				PayloadKind.Feed.ToString(),
				PayloadKind.Collection.ToString()
			});
			break;
		case MethodInstanceType.ChangedIdEnumerator:
		case MethodInstanceType.DeletedIdEnumerator:
			text = "GET";
			text2 = (string.IsNullOrEmpty(text2) ? "application/xml" : text2);
			payloadType = ODataMethodPropertyParser.GetPayloadKind(method, PayloadKind.Collection, new string[2]
			{
				PayloadKind.Feed.ToString(),
				PayloadKind.Collection.ToString()
			});
			break;
		case MethodInstanceType.Associator:
			text = "POST";
			text2 = (string.IsNullOrEmpty(text2) ? "application/xml" : text2);
			payloadType = PayloadKind.Void;
			break;
		case MethodInstanceType.Disassociator:
			text = ODataMethodPropertyParser.GetHttpMethod(method, new string[2] { "POST", "DELETE" });
			text2 = (string.IsNullOrEmpty(text2) ? "application/xml" : text2);
			payloadType = PayloadKind.Void;
			break;
		case MethodInstanceType.Scalar:
			text = "GET";
			text2 = (string.IsNullOrEmpty(text2) ? "application/xml" : text2);
			payloadType = ODataMethodPropertyParser.GetPayloadKind(method, PayloadKind.Property, new string[2]
			{
				PayloadKind.Property.ToString(),
				PayloadKind.Value.ToString()
			});
			break;
		case MethodInstanceType.BinarySecurityDescriptorAccessor:
			text = "GET";
			text2 = (string.IsNullOrEmpty(text2) ? "application/xml" : text2);
			payloadType = ODataMethodPropertyParser.GetPayloadKind(method, PayloadKind.Property, new string[2]
			{
				PayloadKind.Property.ToString(),
				PayloadKind.Value.ToString()
			});
			break;
		case MethodInstanceType.GenericInvoker:
		case MethodInstanceType.AccessChecker:
		case MethodInstanceType.EventSubscriber:
		case MethodInstanceType.EventUnsubscriber:
		{
			text = ODataMethodPropertyParser.GetHttpMethod(method, new string[5] { "GET", "POST", "PUT", "MERGE", "DELETE" });
			bool flag2 = ODataMethodPropertyParser.IsODataServiceOperation(method);
			encodeRequest = string.Compare(text, "POST", StringComparison.OrdinalIgnoreCase) == 0 && !flag2;
			text2 = (string.IsNullOrEmpty(text2) ? "application/atom+xml" : text2);
			payloadType = ODataMethodPropertyParser.GetPayloadKind(method, PayloadKind.Property, Enum.GetNames(typeof(PayloadKind)));
			break;
		}
		case MethodInstanceType.BulkSpecificFinder:
		case MethodInstanceType.BulkAssociatedIdEnumerator:
		case MethodInstanceType.BulkAssociationNavigator:
		case MethodInstanceType.BulkIdEnumerator:
			flag = true;
			break;
		}
		if (!flag)
		{
			result = ExecuteInternal(text, text2, odataConnection, methodInstance, methodInputParameters, methodInputArgs, parameterWithDirectionReturn, payloadType, setupParameters, encodeRequest);
		}
		return result;
	}

	private object ExecuteInternal(string httpMethod, string mimeType, ODataConnection odataConnection, IMethodInstance methodInstance, IParameterCollection methodInputParameters, object[] methodInputArgs, IParameter parameterWithDirectionReturn, PayloadKind payloadType, bool setupParameters, bool encodeRequest)
	{
		object result = null;
		IMethod method = methodInstance.GetMethod();
		string oDataEntityUrl = ODataMethodPropertyParser.GetODataEntityUrl(method);
		if (string.IsNullOrWhiteSpace(oDataEntityUrl))
		{
			throw new InvalidOperationException("Invalid ODataEntity Url in the BDC Model. ODataEntityUrl Null or Empty");
		}
		List<ParameterInputValue> headerInputValues = null;
		List<ParameterInputValue> nonHeaderInputValues = null;
		PrepareInput(methodInputParameters, methodInputArgs, out headerInputValues, out nonHeaderInputValues);
		ULS.SendTraceTag(84179u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "ODataSystemProxy::ODataEntityUrl before parameter substitution : {0}", oDataEntityUrl);
		string text = oDataEntityUrl;
		if (setupParameters)
		{
			text = SetODataUrlParameters(odataConnection.LobSystemStruct, oDataEntityUrl, nonHeaderInputValues);
			ULS.SendTraceTag(84180u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "ODataSystemProxy::ODataEntityUrl after parameter substitution : {0}", text);
		}
		IDictionary<string, string> requestHeaders = GetRequestHeaders(headerInputValues);
		if (ODataSystemPropertyParser.GetBoolean(method.GetProperties(), "ODataSetIFMatchHeader", defaultValue: false))
		{
			MethodInstanceType methodInstanceType = methodInstance.MethodInstanceType;
			SetETagHeader(methodInstanceType, requestHeaders);
		}
		string absoluteODataUrl = odataConnection.GetAbsoluteODataUrl(text);
		using (IBCSODataResponse odataResponseMsg = odataConnection.ExecuteODataServiceRequest(absoluteODataUrl, httpMethod, mimeType, requestHeaders, encodeRequest, nonHeaderInputValues))
		{
			if (parameterWithDirectionReturn != null)
			{
				result = ReadODataResponse(odataConnection, parameterWithDirectionReturn, odataResponseMsg, payloadType, mimeType, requestHeaders);
			}
		}
		return result;
	}

	private void SetETagHeader(MethodInstanceType methodInstType, IDictionary<string, string> requestHeaders)
	{
		if (methodInstType == MethodInstanceType.Deleter || methodInstType == MethodInstanceType.Updater)
		{
			requestHeaders["If-Match"] = "*";
		}
	}

	private void PrepareInput(IParameterCollection methodInputParameters, object[] methodInputArgs, out List<ParameterInputValue> headerInputValues, out List<ParameterInputValue> nonHeaderInputValues)
	{
		headerInputValues = new List<ParameterInputValue>();
		nonHeaderInputValues = new List<ParameterInputValue>();
		int num = 0;
		foreach (IParameter methodInputParameter in methodInputParameters)
		{
			ParameterInputValue parameterInputValue = new ParameterInputValue();
			parameterInputValue.ParameterName = methodInputParameter.Name;
			parameterInputValue.Parameter = methodInputParameter;
			parameterInputValue.Value = methodInputArgs[num++];
			ITypeDescriptor rootTypeDescriptor = methodInputParameter.GetRootTypeDescriptor();
			INamedPropertyDictionary properties = rootTypeDescriptor.GetProperties();
			if (properties.ContainsKey("ODataRequestHeaderName"))
			{
				headerInputValues.Add(parameterInputValue);
			}
			else
			{
				nonHeaderInputValues.Add(parameterInputValue);
			}
		}
		nonHeaderInputValues.Sort(ParameterInputValue.Comparer);
	}

	private string SetODataUrlParameters(ILobSystemStruct lobSystemStruct, string odataEntityUrl, List<ParameterInputValue> inputParamDetails)
	{
		string text = odataEntityUrl;
		foreach (ParameterInputValue inputParamDetail in inputParamDetails)
		{
			IParameter parameter = inputParamDetail.Parameter;
			ITypeDescriptor rootTypeDescriptor = parameter.GetRootTypeDescriptor();
			Type type = parameter.TypeReflector.ResolveDotNetType(rootTypeDescriptor.TypeName, lobSystemStruct);
			if (type.IsAssignableFrom(typeof(DynamicType)) || type.IsAssignableFrom(typeof(DynamicType[])))
			{
				continue;
			}
			string text2 = null;
			if (inputParamDetail.Value != null)
			{
				if (!rootTypeDescriptor.IsSortInput)
				{
					if (type.IsAssignableFrom(typeof(string)))
					{
						text2 = (string)inputParamDetail.Value;
						text2 = text2.Replace("'", "''");
						text2 = Uri.EscapeDataString(text2);
					}
					else if (type.IsAssignableFrom(typeof(DateTime)))
					{
						DateTime dateTime = (DateTime)inputParamDetail.Value;
						text2 = XmlConvert.ToString(dateTime, "yyyy-MM-dd'T'HH:mm:ss.fff");
					}
					else if (type.IsAssignableFrom(typeof(DateTimeOffset)))
					{
						DateTimeOffset dateTimeOffset = (DateTimeOffset)inputParamDetail.Value;
						text2 = XmlConvert.ToString(dateTimeOffset, "yyyy-MM-dd'T'HH:mm:ss.fffZ");
					}
					else if (type.IsAssignableFrom(typeof(TimeSpan)))
					{
						TimeSpan timeSpan = (TimeSpan)inputParamDetail.Value;
						text2 = XmlConvert.ToString(timeSpan);
					}
					else if (type.IsAssignableFrom(typeof(short)))
					{
						short num = (short)inputParamDetail.Value;
						text2 = XmlConvert.ToString(num);
					}
					else if (type.IsAssignableFrom(typeof(int)))
					{
						int num2 = (int)inputParamDetail.Value;
						text2 = XmlConvert.ToString(num2);
					}
					else if (type.IsAssignableFrom(typeof(long)))
					{
						long num3 = (long)inputParamDetail.Value;
						text2 = XmlConvert.ToString(num3);
					}
					else if (type.IsAssignableFrom(typeof(bool)))
					{
						bool flag = (bool)inputParamDetail.Value;
						text2 = XmlConvert.ToString(flag);
					}
					else if (type.IsAssignableFrom(typeof(char)))
					{
						char c = (char)inputParamDetail.Value;
						text2 = XmlConvert.ToString(c);
					}
					else if (type.IsAssignableFrom(typeof(byte)))
					{
						byte b = (byte)inputParamDetail.Value;
						text2 = XmlConvert.ToString(b);
					}
					else if (type.IsAssignableFrom(typeof(sbyte)))
					{
						sbyte b2 = (sbyte)inputParamDetail.Value;
						text2 = XmlConvert.ToString(b2);
					}
					else if (type.IsAssignableFrom(typeof(ushort)))
					{
						ushort num4 = (ushort)inputParamDetail.Value;
						text2 = XmlConvert.ToString(num4);
					}
					else if (type.IsAssignableFrom(typeof(uint)))
					{
						uint num5 = (uint)inputParamDetail.Value;
						text2 = XmlConvert.ToString(num5);
					}
					else if (type.IsAssignableFrom(typeof(ulong)))
					{
						ulong num6 = (ulong)inputParamDetail.Value;
						text2 = XmlConvert.ToString(num6);
					}
					else if (type.IsAssignableFrom(typeof(float)))
					{
						float num7 = (float)inputParamDetail.Value;
						text2 = XmlConvert.ToString(num7);
					}
					else if (type.IsAssignableFrom(typeof(double)))
					{
						double num8 = (double)inputParamDetail.Value;
						text2 = XmlConvert.ToString(num8);
					}
					else if (type.IsAssignableFrom(typeof(decimal)))
					{
						decimal num9 = (decimal)inputParamDetail.Value;
						text2 = XmlConvert.ToString(num9);
					}
					else if (type.IsAssignableFrom(typeof(Guid)))
					{
						Guid guid = (Guid)inputParamDetail.Value;
						text2 = XmlConvert.ToString(guid);
					}
					else
					{
						text2 = inputParamDetail.Value.ToString();
					}
				}
				else
				{
					text2 = inputParamDetail.Value.ToString();
				}
			}
			string name = parameter.Name;
			INamedPropertyDictionary properties = rootTypeDescriptor.GetProperties();
			if (properties.ContainsKey("ODataFilterUrl"))
			{
				string text3 = (string)properties["ODataFilterUrl"];
				string newValue = "true";
				if (text2 != null)
				{
					newValue = text3.Replace(name, text2);
				}
				text = text.Replace(name, newValue);
			}
			else if (text2 != null)
			{
				if (rootTypeDescriptor.IsSortInput)
				{
					text2 = GetODataOrderByParameter(text2);
				}
				text = text.Replace(name, text2);
			}
			else
			{
				text = text.Replace(name, "null");
			}
		}
		return text;
	}

	private object ReadODataResponse(ODataConnection odataConnection, IParameter parameterWithDirectionReturn, IBCSODataResponse odataResponseMsg, PayloadKind payloadKind, string mimeType, IDictionary<string, string> requestHeaders)
	{
		using (new SPMonitoredScope(true, "ODataServiceProxy.ReadODataResponse - Reading OData Response for Payload : " + payloadKind, TraceSeverity.Verbose, new SPExecutionTimeCounter(1000u)))
		{
			object result = null;
			switch (payloadKind)
			{
			case PayloadKind.Feed:
				result = new ODataFeedReader(parameterWithDirectionReturn, connectionManager, odataConnection, odataResponseMsg, mimeType, requestHeaders, connectionExplicitlyManaged);
				break;
			case PayloadKind.Collection:
				result = ODataLibHelper.ReadODataCollection(odataResponseMsg, parameterWithDirectionReturn, odataConnection.ODataMetadata);
				break;
			case PayloadKind.Entry:
				result = ODataLibHelper.ReadODataEntry(odataResponseMsg, parameterWithDirectionReturn, odataConnection.ODataMetadata);
				break;
			case PayloadKind.Property:
				result = ODataLibHelper.ReadODataProperty(odataResponseMsg, parameterWithDirectionReturn, odataConnection.ODataMetadata);
				break;
			case PayloadKind.Value:
				result = ODataLibHelper.ReadODataValue(odataResponseMsg, odataConnection.ODataMetadata);
				break;
			case PayloadKind.Stream:
			{
				Uri uri = ODataLibHelper.ReadODataStreamUri(odataResponseMsg, parameterWithDirectionReturn, odataConnection.ODataMetadata);
				if (uri != null)
				{
					IBCSODataResponse response = odataConnection.ExecuteODataServiceRequest(uri.OriginalString, "GET", "*", requestHeaders);
					result = new ODataStreamingAdapterObject(response, connectionManager, odataConnection, connectionExplicitlyManaged);
				}
				break;
			}
			}
			return result;
		}
	}

	private IDictionary<string, string> GetRequestHeaders(IList<ParameterInputValue> headerInputValues)
	{
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		foreach (ParameterInputValue headerInputValue in headerInputValues)
		{
			IParameter parameter = headerInputValue.Parameter;
			ITypeDescriptor rootTypeDescriptor = parameter.GetRootTypeDescriptor();
			INamedPropertyDictionary properties = rootTypeDescriptor.GetProperties();
			if (properties.ContainsKey("ODataRequestHeaderName"))
			{
				string key = properties["ODataRequestHeaderName"] as string;
				if (headerInputValue.Value != null)
				{
					string value = headerInputValue.Value.ToString();
					dictionary.Add(key, value);
				}
			}
		}
		ILobSystem lobSystem = lobSystemInstance.GetLobSystem();
		SetTraceHeader(lobSystem.GetProperties(), dictionary);
		SetCustomHeaders(lobSystemInstance.GetProperties(), dictionary);
		return dictionary;
	}

	private string GetODataOrderByParameter(string paramValueXml)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (!string.IsNullOrEmpty(paramValueXml))
		{
			List<SortingUtils.SortType> listOfSortTypesFromXml = SortingUtils.GetListOfSortTypesFromXml(paramValueXml);
			if (listOfSortTypesFromXml != null && listOfSortTypesFromXml.Count > 0)
			{
				for (int i = 0; i < listOfSortTypesFromXml.Count; i++)
				{
					if (i > 0)
					{
						stringBuilder.Append(",");
					}
					stringBuilder.Append(listOfSortTypesFromXml[i].ColumnName);
					if (listOfSortTypesFromXml[i].Ascending)
					{
						stringBuilder.Append(" asc");
					}
					else
					{
						stringBuilder.Append(" desc");
					}
				}
			}
		}
		return stringBuilder.ToString();
	}

	private PayloadKind GetAssociationPayloadKind(IParameter returnParameter)
	{
		PayloadKind result = PayloadKind.Entry;
		ITypeDescriptor rootTypeDescriptor = returnParameter.GetRootTypeDescriptor();
		Type dotNetType = returnParameter.TypeReflector.GetDotNetType(rootTypeDescriptor);
		if (dotNetType.IsAssignableFrom(typeof(DynamicType)))
		{
			result = PayloadKind.Entry;
		}
		else if (dotNetType.IsAssignableFrom(typeof(IDynamicTypeEnumerator)))
		{
			result = PayloadKind.Feed;
		}
		return result;
	}

	internal static void SetTraceHeader(INamedPropertyDictionary lobProperties, IDictionary<string, string> headers)
	{
		headers["SPActivityId"] = ULS.CorrelationGetVisibleID().ToString();
		if (!lobProperties.ContainsKey("TraceHeader"))
		{
			return;
		}
		string text = lobProperties["TraceHeader"] as string;
		if (string.IsNullOrWhiteSpace(text))
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemPropertyParser_cs0"), new object[2] { "TraceHeader", text }));
		}
		HttpContext current = HttpContext.Current;
		if (current != null && current.Request != null)
		{
			NameValueCollection headers2 = current.Request.Headers;
			string text2 = headers2[text];
			if (!string.IsNullOrWhiteSpace(text2))
			{
				headers[text] = text2;
				string text3 = (headers["SPConnectionId"] = Guid.NewGuid().ToString());
				ULS.SendTraceTag(2433361u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "ConnectionId header '{0}' with value '{1}' sent in the new http request.", "SPConnectionId", text3);
				ULS.SendTraceTag(2433362u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Trace header '{0}' with value '{1}' detected in the incoming request.", text, text2);
			}
		}
	}

	internal static void SetCustomHeaders(INamedPropertyDictionary properties, Dictionary<string, string> requestHeaders)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (requestHeaders == null)
		{
			throw new ArgumentNullException("requestHeaders");
		}
		foreach (string key in properties.Keys)
		{
			if (key.StartsWith("ODataCustomHeader", StringComparison.OrdinalIgnoreCase))
			{
				string text = key.Substring("ODataCustomHeader".Length).Trim();
				if (string.IsNullOrEmpty(text))
				{
					throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_ODataSystemPropertyParser_cs1"), new object[2]
					{
						key,
						string.Empty
					}));
				}
				string value = properties[key] as string;
				if (!string.IsNullOrWhiteSpace(value))
				{
					requestHeaders[text] = value;
				}
			}
		}
	}
}

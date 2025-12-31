using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Authentication;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.Office.Server.ApplicationRegistry.Runtime;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
internal class BdcClientUtil
{
	public static IEntityInstance FindEntity(Entity entity, string key, LobSystemInstance lobSystemInstance)
	{
		object[] userValues = new object[1] { key };
		return FindEntity(entity, userValues, lobSystemInstance);
	}

	public static IEntityInstance FindEntity(Entity entity, object[] userValues, LobSystemInstance lobSystemInstance)
	{
		IdentifierCollection identifiers = entity.GetIdentifiers();
		Exception ex = null;
		try
		{
			object[] array = new object[identifiers.Count];
			for (int i = 0; i < identifiers.Count; i = checked(i + 1))
			{
				Type identifierType = identifiers[i].IdentifierType;
				if (userValues[i] is string value)
				{
					array[i] = StringUtils.ChangeType(value, identifierType, CultureInfo.CurrentCulture);
				}
				else
				{
					array[i] = Convert.ChangeType(userValues[i], identifierType, CultureInfo.CurrentCulture);
				}
			}
			return entity.FindSpecific(array, lobSystemInstance);
		}
		catch (FormatException ex2)
		{
			ex = ex2;
		}
		catch (InvalidCastException ex3)
		{
			ex = ex3;
		}
		catch (OverflowException ex4)
		{
			ex = ex4;
		}
		if (ex != null)
		{
			ULS.SendTraceTag(947482994u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "The query could not be executed because one or more identifier values could not be converted to the proper type. The exception was: " + ex.ToString());
			throw new ObjectNotFoundException("The query could not be executed because one or more identifier values could not be converted to the proper type.", ex);
		}
		return null;
	}

	public static string GetLocalizedName(MetadataObject mdo)
	{
		if (mdo.ContainsLocalizedDisplayName())
		{
			return mdo.GetLocalizedDisplayName();
		}
		return mdo.GetDefaultDisplayName();
	}

	public static string GetLocalizedName(Field field)
	{
		if (!field.ContainsLocalizedDisplayName)
		{
			return field.DefaultDisplayName;
		}
		return field.LocalizedDisplayName;
	}

	public static string GetLocalizedName(FilterBase filter)
	{
		if (!filter.ContainsLocalizedDisplayName)
		{
			return filter.FilterDescriptor.GetDefaultDisplayName();
		}
		return filter.LocalizedDisplayName;
	}

	public static string ConstructErrorMessage(Exception ex)
	{
		return ConstructErrorMessage(ex, string.Empty, string.Empty, execution: true, javaScriptSsoUrl: false, null);
	}

	public static string ConstructErrorMessage(Exception ex, LobSystemInstance sysInst, Entity entity, bool execution)
	{
		return ConstructErrorMessage(ex, sysInst, entity, execution, javaScriptSsoUrl: false);
	}

	public static string ConstructErrorMessage(Exception ex, LobSystemInstance sysInst, Entity entity, bool execution, bool javaScriptSsoUrl)
	{
		string systemName = string.Empty;
		string entityName = string.Empty;
		try
		{
			if (sysInst != null)
			{
				systemName = GetLocalizedName(sysInst);
			}
			if (entity != null)
			{
				entityName = GetLocalizedName(entity);
			}
		}
		catch (MetadataException ex2)
		{
			ULS.SendTraceTag(946433334u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in BdcClientUtil.ConstructErrorMessage " + ex2.ToString());
		}
		catch (Exception ex3)
		{
			ULS.SendExceptionTag(947205999u, ULSCat.msoulscat_SPS_BusinessData, ex3);
		}
		if (ex is MetadataException || ex is AccessDeniedException || ex is ObjectNotFoundException || ex is SecureStoreException || ex is CannotConnectException)
		{
			return ConstructErrorMessage(ex, systemName, entityName, execution, javaScriptSsoUrl, null);
		}
		string ssoCredentialUrl = TryComputingSsoUrl(sysInst, javaScriptSsoUrl);
		return ConstructErrorMessage(ex, systemName, entityName, execution, javaScriptSsoUrl, ssoCredentialUrl);
	}

	public static string ConstructErrorMessage(Exception ex, string systemName, string entityName, bool execution)
	{
		return ConstructErrorMessage(ex, systemName, entityName, execution, javaScriptSsoUrl: false, null);
	}

	public static string ConstructErrorMessage(Exception ex, string systemName, string entityName, bool execution, bool javaScriptSsoUrl, string ssoCredentialUrl)
	{
		SecureStoreCredentialsNotFoundException ex2 = null;
		SecureStoreException ex3 = null;
		Win32Exception ex4 = null;
		if (string.IsNullOrEmpty(systemName))
		{
			systemName = StringResourceManager.GetString(LocStringId.BdcClients_System_Text);
		}
		if (string.IsNullOrEmpty(entityName))
		{
			entityName = StringResourceManager.GetString(LocStringId.BdcClients_Entity_Text);
		}
		if (ex is AccessDeniedException)
		{
			return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BdcClients_BdcAccessDenied_Error), new object[2]
			{
				SPEncode.HtmlEncode(entityName),
				SPEncode.HtmlEncode(systemName)
			});
		}
		if (ex is ObjectNotFoundException)
		{
			return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BdcClients_ItemNotFound_Error), new object[1] { SPEncode.HtmlEncode(systemName) });
		}
		if (ex is MetadataObjectNotFoundException)
		{
			return StringResourceManager.GetString(LocStringId.BdcClients_MetaDataObjectNotFound_Error);
		}
		if (ex is MetadataException)
		{
			return StringResourceManager.GetString(LocStringId.BdcClients_MetaData_Error);
		}
		if (ex is CannotConnectException)
		{
			return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BdcClients_CannotConnect_Error), new object[1] { SPEncode.HtmlEncode(systemName) });
		}
		if (ex is SecureStoreCredentialsNotFoundException ex5)
		{
			try
			{
				string text = ((ex5.CredentialManagementUrl != null) ? ex5.CredentialManagementUrl.ToString() : string.Empty);
				string targetApplicationId = ex5.TargetApplicationId;
				if (text != null)
				{
					if (javaScriptSsoUrl)
					{
						text = string.Format(CultureInfo.InvariantCulture, "\"javascript:\" onclick=window.open(\"{0}\")", new object[1] { text });
					}
					return string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.BdcClients_SsoNoCreds_Error), new object[2] { text, targetApplicationId });
				}
				return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BdcClients_SsoAccessDenied_Error), new object[1] { systemName });
			}
			catch (Exception ex6)
			{
				ULS.SendExceptionTag(947206000u, ULSCat.msoulscat_SPS_BusinessData, ex6);
				return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BdcClients_SsoAccessDenied_Error), new object[1] { systemName });
			}
		}
		if (ex is SecureStoreException ex7)
		{
			return ex7.Message;
		}
		if (ex is AuthenticationException)
		{
			return GetAccessDeniedErrorString(ssoCredentialUrl, systemName);
		}
		if (ex is Win32Exception { NativeErrorCode: 1326 })
		{
			return GetAccessDeniedErrorString(ssoCredentialUrl, systemName);
		}
		ULS.SendExceptionTag(947206001u, ULSCat.msoulscat_SPS_BusinessData, ex);
		if (execution)
		{
			if (!string.IsNullOrEmpty(ssoCredentialUrl))
			{
				return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BdcClients_ExecutionWithSsoCreds_Error), new object[2]
				{
					SPEncode.HtmlEncode(systemName),
					ssoCredentialUrl
				});
			}
			return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BdcClients_GenericExecution_Error), new object[1] { SPEncode.HtmlEncode(systemName) });
		}
		return StringResourceManager.GetString(LocStringId.BdcClients_Unknown_Error);
	}

	private static string TryComputingSsoUrl(LobSystemInstance sysInst, bool javaScriptSsoUrl)
	{
		try
		{
			if (sysInst == null)
			{
				return null;
			}
			if (PortalContext.Current == null)
			{
				return null;
			}
			string text = null;
			string result = null;
			NamedPropertyDictionary properties = sysInst.GetProperties();
			if (properties.ContainsKey("SsoApplicationId"))
			{
				text = Convert.ToString(properties["SsoApplicationId"], CultureInfo.InvariantCulture);
			}
			else if (properties.ContainsKey("WebServiceSsoApplicationId"))
			{
				text = Convert.ToString(properties["WebServiceSsoApplicationId"], CultureInfo.InvariantCulture);
			}
			if (!string.IsNullOrEmpty(text))
			{
				ISecureStoreProviderExtended secureStoreProviderExtended = SecureStoreProviderFactory.Create() as ISecureStoreProviderExtended;
				Uri uri = null;
				if (secureStoreProviderExtended != null)
				{
					try
					{
						ITargetApplicationDefinition targetApplication = secureStoreProviderExtended.GetTargetApplication(text);
						if ((targetApplication.Type & TargetApplicationType.Group) == 0)
						{
							uri = targetApplication.CredentialManagementUrl;
							if (uri != null)
							{
								result = ((!javaScriptSsoUrl) ? uri.ToString() : string.Format(CultureInfo.InvariantCulture, "\"javascript:\" onclick=window.open(\"{0}\")", new object[1] { uri.ToString() }));
							}
						}
					}
					catch (SecureStoreException)
					{
					}
				}
				return result;
			}
		}
		catch (Exception ex2)
		{
			ULS.SendExceptionTag(947206002u, ULSCat.msoulscat_SPS_BusinessData, ex2);
		}
		return null;
	}

	private static string GetAccessDeniedErrorString(string ssoCredentialUrl, string systemName)
	{
		if (!string.IsNullOrEmpty(ssoCredentialUrl))
		{
			return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BdcClients_SsoExpiredCreds_Error), new object[2]
			{
				SPEncode.HtmlEncode(systemName),
				ssoCredentialUrl
			});
		}
		return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BdcClients_SsoAccessDenied_Error), new object[1] { systemName });
	}

	public static bool CheckPropertyValue(MetadataObject mdo, string propertyName, Type type, object value)
	{
		NamedPropertyDictionary properties = mdo.GetProperties();
		if (properties.ContainsKey(propertyName))
		{
			object obj = properties[propertyName];
			if (obj != null && obj.GetType() == type)
			{
				return obj.Equals(value);
			}
		}
		return false;
	}

	public static string GetMappedUrl(string url)
	{
		if (string.IsNullOrEmpty(url))
		{
			return url;
		}
		int num = url.IndexOf('?');
		string text;
		if (num == -1)
		{
			text = null;
		}
		else
		{
			text = url.Substring(num);
			url = url.Substring(0, num);
		}
		url = ServerApplication.GetCanonicalUrl(url);
		url = ServerApplication.GetMappedUrl(url);
		url = SPHttpUtility.UrlPathDecode(url, allowHashParameter: true);
		if (text != null)
		{
			return url + text;
		}
		return url;
	}

	public static bool FilterIsComparisonEqualsFilter(FilterBase filter)
	{
		if (!(filter is ComparisonFilter comparisonFilter))
		{
			return false;
		}
		return comparisonFilter.Operator == ComparisonFilter.Comparator.Equals;
	}

	public static bool HasRenderer(Field field)
	{
		NamedPropertyDictionary properties = field.TypeDescriptor.GetProperties();
		if (!properties.ContainsKey("ComplexFormatting"))
		{
			return properties.ContainsKey("RendererDefinition");
		}
		return true;
	}
}

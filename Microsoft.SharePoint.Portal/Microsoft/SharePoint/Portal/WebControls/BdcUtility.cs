using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Text;
using System.Web;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.EvaluatorModeProvisioning;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class BdcUtility
{
	internal static class BdcAccessorMatchValidators
	{
		public static bool ValidateEntitySecurity(IMetadataObject metadataObject)
		{
			if (!(metadataObject is IEntity entity))
			{
				return true;
			}
			return entity.GetAccessControlList().AccessCheck(BdcRights.SelectableInClients);
		}

		public static bool ValidateFindSpecificExistence(IMetadataObject metadataObject)
		{
			if (!(metadataObject is IEntity entity))
			{
				return true;
			}
			return entity.GetMethodInstances(MethodInstanceType.SpecificFinder).Count > 0;
		}

		public static bool ValidateFinderExistence(IMetadataObject metadataObject)
		{
			if (!(metadataObject is IEntity entity))
			{
				return true;
			}
			return entity.GetMethodInstances(MethodInstanceType.Finder).Count > 0;
		}

		public static bool ValidateDestinationAssociationExistence(IMetadataObject metadataObject)
		{
			if (!(metadataObject is IEntity entity))
			{
				return true;
			}
			if (entity.GetDestinationAssociations().Count != 0)
			{
				return true;
			}
			return false;
		}

		public static bool ValidateFindSpecificOrFindFilteredExistence(IMetadataObject metadataObject)
		{
			if (!(metadataObject is IEntity entity))
			{
				return true;
			}
			if (entity.GetMethodInstances(MethodInstanceType.SpecificFinder).Count <= 0)
			{
				return entity.GetMethodInstances(MethodInstanceType.Finder).Count > 0;
			}
			return true;
		}

		public static bool ValidateSingleIdentifierExistence(IMetadataObject metadataObject)
		{
			if (!(metadataObject is IEntity entity))
			{
				return true;
			}
			if (entity.GetIdentifierCount() == 1)
			{
				return true;
			}
			return false;
		}
	}

	private const string O12LobSystemInstanceUpgradedPropertyName = "__Upgraded";

	private const char separator = ' ';

	private const string AllLobSystemsWildCard = "*";

	internal const string EntityNameParameterName = "EntityName";

	internal const string EntityNamespaceParameterName = "EntityNamespace";

	internal const string LobSystemInstanceNameParameterName = "LOBSystemInstanceName";

	internal const string ActionNameParameterName = "ActionName";

	internal const string ItemIdParameterName = "ItemID";

	public static IMetadataCatalog GetMetadataCatalog()
	{
		IMetadataCatalog metadataCatalog = null;
		BdcService value = SPFarm.Local.Services.GetValue<BdcService>(string.Empty);
		if (value == null)
		{
			ULS.SendTraceTag(1714435128u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Monitorable, "Failed to determine a BdcService object in the current set of services.");
		}
		else
		{
			metadataCatalog = value.GetDatabaseBackedMetadataCatalog(SPServiceContext.Current);
			if (metadataCatalog == null)
			{
				ULS.SendTraceTag(1714435129u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Monitorable, "Failed to determine a default metadata catalog using the current service context from the BdcService \"{0}\".", value.Name);
			}
		}
		return metadataCatalog;
	}

	public static IEntityInstance FindEntity(IEntity entity, string finderName, string key, ILobSystemInstance lobSystemInstance)
	{
		object[] userValues = new object[1] { key };
		return FindEntity(entity, finderName, userValues, lobSystemInstance);
	}

	public static IEntityInstance FindEntity(IEntity entity, string finderName, object[] userValues, ILobSystemInstance lobSystemInstance)
	{
		IIdentifierCollection identifiers = entity.GetIdentifiers();
		Exception ex = null;
		try
		{
			Identity identity = null;
			object[] array = new object[identifiers.Count];
			for (int i = 0; i < identifiers.Count; i = checked(i + 1))
			{
				Type identifierType = identifiers[i].IdentifierType;
				if (userValues[i] is string text)
				{
					try
					{
						array[i] = ChangeType(text, identifierType, CultureInfo.CurrentCulture);
					}
					catch (FormatException)
					{
						identity = Identity.Deserialize(text);
					}
				}
				else
				{
					array[i] = Convert.ChangeType(userValues[i], identifierType, CultureInfo.CurrentCulture);
				}
			}
			if (identity == null)
			{
				identity = new Identity(array);
			}
			return entity.FindSpecific(identity, finderName, lobSystemInstance, readNow: false);
		}
		catch (FormatException ex3)
		{
			ex = ex3;
		}
		catch (InvalidCastException ex4)
		{
			ex = ex4;
		}
		catch (OverflowException ex5)
		{
			ex = ex5;
		}
		catch (InvalidDataException ex6)
		{
			ex = ex6;
		}
		catch (ArgumentOutOfRangeException ex7)
		{
			ex = ex7;
		}
		if (ex != null)
		{
			string text2 = string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.BusinessDataWebPart_Cannot_Convert_Identifier_Value), new object[1] { ex.ToString() });
			ULS.SendTraceTag(962884460u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, text2);
			throw new ObjectNotFoundException(text2, ex);
		}
		return null;
	}

	public static object ChangeType(string value, Type destinationType, IFormatProvider culture)
	{
		bool flag = value == null || value.GetType() == typeof(string);
		string text = (flag ? value : null);
		if (destinationType.IsGenericType && !destinationType.ContainsGenericParameters)
		{
			Type genericTypeDefinition = destinationType.GetGenericTypeDefinition();
			if (genericTypeDefinition == typeof(Nullable<>))
			{
				if (flag && string.IsNullOrEmpty(text))
				{
					return null;
				}
				destinationType = destinationType.GetGenericArguments()[0];
			}
		}
		if (flag)
		{
			if (destinationType == typeof(Guid))
			{
				if (string.IsNullOrEmpty(text))
				{
					throw new InvalidCastException();
				}
				return new Guid(text);
			}
			if (destinationType.IsEnum)
			{
				if (string.IsNullOrEmpty(text))
				{
					throw new InvalidCastException();
				}
				try
				{
					return Enum.Parse(destinationType, text, ignoreCase: true);
				}
				catch (ArgumentException)
				{
					throw new InvalidCastException();
				}
			}
		}
		return Convert.ChangeType(value, destinationType, culture);
	}

	public static string GetLocalizedName(IMetadataObject mdo)
	{
		if (mdo.ContainsLocalizedDisplayName())
		{
			return mdo.GetLocalizedDisplayName();
		}
		return mdo.GetDefaultDisplayName();
	}

	public static string GetLocalizedName(IField field)
	{
		if (!field.ContainsLocalizedDisplayName)
		{
			return field.DefaultDisplayName;
		}
		return field.LocalizedDisplayName;
	}

	public static string GetLocalizedName(IFilter filter)
	{
		if (!filter.FilterDescriptor.ContainsLocalizedDisplayName())
		{
			return filter.FilterDescriptor.GetDefaultDisplayName();
		}
		return filter.FilterDescriptor.GetLocalizedDisplayName();
	}

	public static IEntity GetEntity(IMetadataCatalog catalog, string entityNamespace, string entityName)
	{
		return catalog.GetEntity(entityNamespace, entityName);
	}

	public static IEntity GetEntity(IMetadataCatalog catalog, IEntityWebPart webPart)
	{
		IEntity entity = null;
		if (webPart.EntityId > 0 && catalog is DatabaseBackedMetadataCatalog databaseBackedMetadataCatalog)
		{
			IEntity entity2 = null;
			try
			{
				entity2 = databaseBackedMetadataCatalog.GetById(checked((uint)webPart.EntityId), typeof(IEntity)) as IEntity;
			}
			catch (MetadataObjectNotFoundException ex)
			{
				ULS.SendTraceTag(1717909872u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Monitorable, "IEntity could not  be retrieved using the MetadataObjectId. EntityId: " + webPart.EntityId.ToString(CultureInfo.InvariantCulture) + ". Error: " + ex.ToString());
			}
			if (entity2 != null && entity2.Namespace == webPart.EntityNamespace && entity2.Name == webPart.EntityName)
			{
				entity = entity2;
			}
		}
		if (entity == null)
		{
			entity = GetEntity(catalog, webPart.EntityNamespace, webPart.EntityName);
		}
		return entity;
	}

	public static ILobSystemInstance GetLobSystemInstance(IMetadataCatalog catalog, string entityNamespace, string entityName, string lobSystemInstanceName)
	{
		ILobSystemInstance result = null;
		IEntity entity = GetEntity(catalog, entityNamespace, entityName);
		if (entity != null)
		{
			result = entity.GetLobSystem().GetLobSystemInstances()[lobSystemInstanceName];
		}
		return result;
	}

	public static string GetItemIdFromIdentity(string identityString)
	{
		string result = null;
		object[] identifierValuesFromIdentity = GetIdentifierValuesFromIdentity(identityString);
		if (identifierValuesFromIdentity != null && identifierValuesFromIdentity.Length > 0)
		{
			result = Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.EncodeEntityInstanceId(identifierValuesFromIdentity);
		}
		return result;
	}

	public static object[] GetIdentifierValuesFromIdentity(string identityString)
	{
		object[] result = null;
		if (!string.IsNullOrEmpty(identityString))
		{
			Identity identity = null;
			try
			{
				identity = Identity.Deserialize(identityString);
				if (identity != null)
				{
					result = identity.GetIdentifierValues();
				}
			}
			catch (Exception)
			{
				result = null;
			}
		}
		return result;
	}

	public static IMethodInstance GetDefaultMethod(IEntity entity, MethodInstanceType methodInstanceType)
	{
		IMethodInstance methodInstance = null;
		if (methodInstanceType == MethodInstanceType.AssociationNavigator)
		{
			methodInstance = GetDefaultAssociation(entity);
		}
		else
		{
			foreach (IMethodInstance value in entity.GetMethodInstances(methodInstanceType).Values)
			{
				if (value.IsDefault)
				{
					methodInstance = value;
					break;
				}
				if (methodInstance == null)
				{
					methodInstance = value;
				}
			}
		}
		return methodInstance;
	}

	public static IAssociation GetDefaultAssociation(IEntity entity)
	{
		IAssociation association = null;
		foreach (IAssociation value in entity.GetDestinationAssociations().Values)
		{
			if (value.IsDefault)
			{
				association = value;
				break;
			}
			if (association == null)
			{
				association = value;
			}
		}
		return association;
	}

	public static ILobSystem GetLobSystemOfInstanceBeforeUpgrade(string lobSystemInstanceName)
	{
		ILobSystem lobSystem = null;
		foreach (ILobSystem value in GetMetadataCatalog().GetLobSystems("*").Values)
		{
			foreach (ILobSystemInstance value2 in value.GetLobSystemInstances().Values)
			{
				if (value2.Name == lobSystemInstanceName && CheckPropertyValue(value2, "__Upgraded", typeof(bool), true))
				{
					lobSystem = value;
					break;
				}
			}
			if (lobSystem != null)
			{
				break;
			}
		}
		return lobSystem;
	}

	public static string GetActionRedirectUrl(IEntityWebPart webPart, string actionName, string itemId)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (webPart != null)
		{
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, SPUtility.GetWebLayoutsFolder(SPContext.Current.Web) + "ActionRedirect.aspx?{0}={1}&{2}={3}&{4}={5}", "EntityNamespace", HttpUtility.UrlEncode(webPart.EntityNamespace), "EntityName", HttpUtility.UrlEncode(webPart.EntityName), "LOBSystemInstanceName", HttpUtility.UrlEncode(webPart.LobSystemInstanceName)));
			if (!string.IsNullOrEmpty(actionName))
			{
				stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "&{0}={1}", new object[2]
				{
					"ActionName",
					HttpUtility.UrlEncode(actionName)
				}));
			}
			if (!string.IsNullOrEmpty(itemId))
			{
				stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "&{0}={1}", new object[2]
				{
					"ItemID",
					HttpUtility.UrlEncode(itemId)
				}));
			}
		}
		return stringBuilder.ToString();
	}

	public static bool HasTimeBombDetonatedForBdcWebParts()
	{
		if (!OfficeServerProducts.IsInstalled(OfficeServerProductToProvision.SearchServer))
		{
			return Licensing.HasExpired;
		}
		return false;
	}

	public static string ConstructErrorMessage(Exception ex, ILobSystemInstance sysInst, IEntity entity, bool execution, bool displayCredentialsLink)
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
			ULS.SendTraceTag(962884461u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in BdcUtility.ConstructErrorMessage " + ex2.ToString());
		}
		catch (Exception ex3)
		{
			ULS.SendExceptionTag(962884462u, ULSCat.msoulscat_SPS_BusinessData, ex3);
		}
		return ConstructErrorMessage(ex, systemName, entityName, execution, displayCredentialsLink);
	}

	public static string ConstructErrorMessage(Exception ex, string systemName, string entityName, bool execution, bool displayCredentialsLink)
	{
		string empty = string.Empty;
		AuthenticationException ex2 = null;
		if (string.IsNullOrEmpty(systemName))
		{
			systemName = SPResource.GetString("BDCSystemText");
		}
		if (string.IsNullOrEmpty(entityName))
		{
			entityName = SPResource.GetString("BDCEntityText");
		}
		if (ex is AccessDeniedException)
		{
			empty = SPResource.GetString("BDCAccessDeniedError");
		}
		else if (ex is ObjectNotFoundException)
		{
			empty = string.Format(CultureInfo.CurrentCulture, SPResource.GetString("BDCItemNotFoundError"), new object[1] { SPEncode.HtmlEncode(systemName) });
		}
		else if (ex is MetadataObjectNotFoundException)
		{
			empty = SPResource.GetString("BDCMetaDataObjectNotFoundError");
		}
		else if (ex is MetadataException)
		{
			empty = SPResource.GetString("BDCMetaDataError");
		}
		else if (ex is AuthenticationException bdcAuthenticationException)
		{
			empty = GetAccessDeniedErrorString(bdcAuthenticationException, displayCredentialsLink);
		}
		else if (ex is CannotConnectException)
		{
			empty = string.Format(CultureInfo.CurrentCulture, SPResource.GetString("BDCCannotConnectError"), new object[1] { SPEncode.HtmlEncode(systemName) });
		}
		else
		{
			ULS.SendExceptionTag(962884463u, ULSCat.msoulscat_SPS_BusinessData, ex);
			empty = ((!execution) ? SPResource.GetString("BDCUnknownError") : string.Format(CultureInfo.CurrentCulture, SPResource.GetString("BDCGenericExecutionError"), new object[1] { SPEncode.HtmlEncode(systemName) }));
		}
		empty = AppendCorrelationIdLine(empty);
		if (ex is RuntimeException)
		{
			empty = empty + "<br/>" + SPEncode.HtmlEncode(ex.Message);
		}
		return empty.ToString();
	}

	public static string AppendCorrelationIdLine(string message)
	{
		string text = message + "<br/>";
		if (CultureInfo.CurrentUICulture.TextInfo.IsRightToLeft)
		{
			return text + ULS.CorrelationGetVisibleID().ToString() + SPResource.GetString("ErrorPageRequestGuid");
		}
		return text + SPResource.GetString("ErrorPageRequestGuid") + ULS.CorrelationGetVisibleID().ToString();
	}

	public static string GetAccessDeniedErrorString(AuthenticationException bdcAuthenticationException, bool displayCredentialsLink)
	{
		string result = null;
		if (bdcAuthenticationException != null)
		{
			string text = null;
			if (displayCredentialsLink && bdcAuthenticationException.CredentialEntryUrl != null)
			{
				string text2 = null;
				if (bdcAuthenticationException.CredentialEntryUrl.IsAbsoluteUri)
				{
					text2 = bdcAuthenticationException.CredentialEntryUrl.AbsoluteUri;
				}
				else
				{
					string text3 = bdcAuthenticationException.CredentialEntryUrl.ToString();
					if (!string.IsNullOrEmpty(text3))
					{
						if (text3.StartsWith(SPUtility.WebRelativeUrlPrefix, StringComparison.OrdinalIgnoreCase))
						{
							text3 = SPUtility.GetServerRelativeUrlFromPrefixedUrl(text3);
							text2 = SPUrlUtility.CombineUrl(SPContext.Current.Web.Url, text3);
						}
						else
						{
							text3 = SPUtility.GetServerRelativeUrlFromPrefixedUrl(text3);
							text2 = SPUrlUtility.CombineUrl(SPContext.Current.Site.Url, text3);
						}
					}
				}
				if (!string.IsNullOrEmpty(text2))
				{
					text2 = GetMappedUrl(text2);
					StringBuilder stringBuilder = new StringBuilder();
					stringBuilder.Append("<a href=\"");
					stringBuilder.Append(text2);
					stringBuilder.Append("\">");
					stringBuilder.Append(SPEncode.HtmlEncode(SPResource.GetString("BusinessData_InvalidCredentials_Url")));
					stringBuilder.Append("</a>");
					text = stringBuilder.ToString();
				}
			}
			if (string.IsNullOrEmpty(text))
			{
				text = SPEncode.HtmlEncode(SPResource.GetString("BusinessData_InvalidCredentials_NoUrl"));
			}
			result = string.Format(CultureInfo.CurrentUICulture, SPEncode.HtmlEncode(SPResource.GetString("BusinessData_InvalidCredentials")), new object[1] { text });
		}
		return result;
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

	public static bool AreStringsEquivalent(string left, string right)
	{
		bool result = false;
		if (string.IsNullOrEmpty(left) && string.IsNullOrEmpty(right))
		{
			result = true;
		}
		else if (left == right)
		{
			result = true;
		}
		return result;
	}

	public static bool CheckPropertyValue(IMetadataObject mdo, string propertyName, Type type, object value)
	{
		INamedPropertyDictionary properties = mdo.GetProperties();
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

	public static string CombineStrings(string[] strings)
	{
		StringBuilder stringBuilder = new StringBuilder();
		int num = 0;
		checked
		{
			foreach (string text in strings)
			{
				string text2 = ((text != null) ? (text.Length + 1).ToString(CultureInfo.InvariantCulture) : string.Empty) + ' ';
				stringBuilder.Insert(num, text2);
				num += text2.Length;
				stringBuilder.Append(text + ' ');
			}
			stringBuilder.Append(num.ToString(CultureInfo.InvariantCulture));
			return SPHttpUtility.UrlKeyValueEncode(stringBuilder.ToString());
		}
	}

	public static string[] SplitStrings(string combinedEncoded)
	{
		string[] array = null;
		ArrayList arrayList = new ArrayList();
		checked
		{
			if ("0" == combinedEncoded)
			{
				array = new string[0];
			}
			else
			{
				try
				{
					string text = SPHttpUtility.UrlKeyValueDecode(combinedEncoded);
					string[] array2 = text.Split(new char[1] { ' ' }, StringSplitOptions.None);
					int result = 0;
					if (!int.TryParse(array2[array2.Length - 1], NumberStyles.Integer, CultureInfo.InvariantCulture, out result))
					{
						throw new ArgumentException(string.Empty, "combinedEncoded");
					}
					int num = text.LastIndexOf(' ');
					string text2 = text.Substring(result, num - result);
					int length = text2.Length;
					int num2 = 0;
					int num3 = 0;
					while (num3 < length)
					{
						string text3 = array2[num2];
						int result2 = 1;
						if (text3 != null && text3.Length == 0)
						{
							arrayList.Add(null);
						}
						else
						{
							if (!int.TryParse(text3, NumberStyles.Integer, CultureInfo.InvariantCulture, out result2))
							{
								throw new ArgumentException(string.Empty, "combinedEncoded");
							}
							arrayList.Add(text2.Substring(num3, result2 - 1));
						}
						num3 += result2;
						num2++;
					}
					array = new string[arrayList.Count];
					arrayList.CopyTo(array);
				}
				catch (Exception innerException)
				{
					throw new ArgumentException(string.Empty, "combinedEncoded", innerException);
				}
			}
			return array;
		}
	}

	public static IView GetDefaultView(IEntity entity)
	{
		return GetDefaultView(entity, MethodInstanceType.Finder);
	}

	public static IView GetDefaultView(IEntity entity, MethodInstanceType methodInstanceType)
	{
		IView result = null;
		INamedMethodInstanceDictionary methodInstances = entity.GetMethodInstances(methodInstanceType);
		foreach (IMethodInstance value in methodInstances.Values)
		{
			if (value.IsDefault)
			{
				result = entity.GetFinderView(value.Name);
				break;
			}
		}
		return result;
	}

	public static bool ShouldDisplayFieldByDefault(IField field, string hideByDefaultPropertyName)
	{
		return ShouldDisplayFieldByDefault(field, hideByDefaultPropertyName, null);
	}

	public static bool ShouldDisplayFieldByDefault(IField field, string hideByDefaultPropertyName, IView view)
	{
		bool result = false;
		if (field != null)
		{
			ITypeDescriptor typeDescriptor = field.TypeDescriptor;
			if (string.IsNullOrEmpty(hideByDefaultPropertyName) || !CheckPropertyValue(typeDescriptor, hideByDefaultPropertyName, typeof(bool), true))
			{
				if (typeDescriptor.GetProperties().ContainsKey("ComplexFormatting"))
				{
					result = true;
				}
				else
				{
					Type type = null;
					type = ((view == null) ? typeDescriptor.GetParameter().TypeReflector.GetDotNetType(typeDescriptor) : view.GetType(typeDescriptor.Name));
					if (type != null && type != typeof(byte[]) && type != typeof(char[]))
					{
						result = true;
					}
				}
			}
		}
		return result;
	}
}

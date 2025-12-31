using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Xml;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.DocumentManagement;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
internal abstract class CommonUtility
{
	internal static class RecordsRepositoryCustomProperty
	{
		internal const string FileSubmissionCustomPropertyType = "OfficialFileCustomType";

		internal const string FileSubmissionActionPropertyName = "OfficialFileAction";

		internal const string FileSubmissionAuditHistoryPropertyName = "AuditHistory";

		internal const string FileSubmissionAuditHistoryPropertyType = "Xml";
	}

	internal abstract class RoutingHelpers
	{
		internal static bool IsRoutingEnabledInWeb(SPWeb web)
		{
			SPFeature sPFeature = null;
			if (web.Features != null)
			{
				sPFeature = web.Features[DlcFeatureIds.DocumentRouting];
			}
			return sPFeature != null;
		}
	}

	internal const string SharePointSystemLogin = "SHAREPOINT\\system";

	internal const string FinalUrlParam = "Fnl";

	internal const string LinkUrlParam = "Lnk";

	internal const string MultiUserValueFormat = "-1{0}{1}";

	public const string CheckedOutFilesQuery = "<Where><IsNotNull><FieldRef Name='CheckoutUser'/></IsNotNull></Where>";

	internal static string LookUpFieldDelimiter = SPFieldMultiColumnValue.Delimiter;

	internal static readonly string[] LookUpFieldDelimiters = new string[1] { LookUpFieldDelimiter };

	internal static string StubPropertyKey => "vti_LinkFile";

	internal static void AddEventHandler(SPList list, string name, Type classType, SPEventReceiverType type, int sequenceNumber)
	{
		AddEventHandler(list.EventReceivers, name, classType, type, sequenceNumber, SPEventReceiverSynchronization.Default);
	}

	internal static void AddEventHandler(SPList list, string name, Type classType, SPEventReceiverType type, int sequenceNumber, SPEventReceiverSynchronization synchronization)
	{
		AddEventHandler(list.EventReceivers, name, classType, type, sequenceNumber, synchronization);
	}

	internal static void AddEventHandler(SPList list, string name, string assemblyName, string className, SPEventReceiverType type, int sequenceNumber)
	{
		AddEventHandler(list.EventReceivers, name, assemblyName, className, type, sequenceNumber);
	}

	internal static void AddEventHandler(SPContentType ct, string name, Type classType, SPEventReceiverType type, int sequenceNumber)
	{
		AddEventHandler(ct, name, classType, type, sequenceNumber, SPEventReceiverSynchronization.Default);
	}

	internal static void AddEventHandler(SPContentType ct, string name, Type classType, SPEventReceiverType type, int sequenceNumber, SPEventReceiverSynchronization synchronization)
	{
		if (ct.ParentList != null)
		{
			AddEventHandler(ct.ParentList, name, classType, type, sequenceNumber, synchronization);
		}
		else
		{
			AddEventHandler(ct.EventReceivers, name, classType, type, sequenceNumber, synchronization);
		}
	}

	internal static void AddEventHandler(SPContentType ct, string name, string assemblyName, string className, SPEventReceiverType type, int sequenceNumber)
	{
		if (ct.ParentList != null)
		{
			AddEventHandler(ct.ParentList, name, assemblyName, className, type, sequenceNumber);
		}
		else
		{
			AddEventHandler(ct.EventReceivers, name, assemblyName, className, type, sequenceNumber);
		}
	}

	internal static void AddEventHandler(SPEventReceiverDefinitionCollection sperdcol, string name, Type classType, SPEventReceiverType type, int sequenceNumber)
	{
		AddEventHandler(sperdcol, name, classType, type, sequenceNumber, SPEventReceiverSynchronization.Default);
	}

	internal static void AddEventHandler(SPEventReceiverDefinitionCollection sperdcol, string name, Type classType, SPEventReceiverType type, int sequenceNumber, SPEventReceiverSynchronization synchronization)
	{
		if (classType == null)
		{
			throw new ArgumentNullException("classType");
		}
		AddEventHandler(sperdcol, name, classType.Assembly.FullName, classType.FullName, type, sequenceNumber, synchronization);
	}

	internal static void AddEventHandler(SPEventReceiverDefinitionCollection sperdcol, string name, string assemblyName, string className, SPEventReceiverType type, int sequenceNumber)
	{
		AddEventHandler(sperdcol, name, assemblyName, className, type, sequenceNumber, SPEventReceiverSynchronization.Default);
	}

	internal static void AddEventHandler(SPEventReceiverDefinitionCollection sperdcol, string name, string assemblyName, string className, SPEventReceiverType type, int sequenceNumber, SPEventReceiverSynchronization synchronization)
	{
		CommonUtilities.AddEventHandler(sperdcol, name, assemblyName, className, type, sequenceNumber, synchronization);
	}

	internal static void RemoveEventHandler(SPList list, string name, SPEventReceiverType type)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		RemoveEventHandler(list.EventReceivers, name, type);
	}

	internal static void RemoveEventHandler(SPContentType ct, string name, SPEventReceiverType type)
	{
		if (ct == null)
		{
			throw new ArgumentNullException("ct");
		}
		ULS.SendTraceTag(1953855599u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Removing event receiver from content type={0} with name={1}.", ct.Name, name);
		if (ct.ParentList != null)
		{
			RemoveEventHandler(ct.ParentList, name, type);
		}
		else
		{
			RemoveEventHandler(ct.EventReceivers, name, type);
		}
	}

	internal static void RemoveEventHandler(SPEventReceiverDefinitionCollection sperdcol, string name)
	{
		if (sperdcol == null)
		{
			throw new ArgumentNullException("sperdcol");
		}
		for (int num = sperdcol.Count - 1; num >= 0; num--)
		{
			SPEventReceiverDefinition sPEventReceiverDefinition = sperdcol[num];
			if (sPEventReceiverDefinition.Name == name)
			{
				sPEventReceiverDefinition.Delete();
			}
		}
	}

	internal static void RemoveEventHandler(SPEventReceiverDefinitionCollection sperdcol, string name, SPEventReceiverType type)
	{
		if (sperdcol == null)
		{
			throw new ArgumentNullException("sperdcol");
		}
		for (int num = sperdcol.Count - 1; num >= 0; num--)
		{
			SPEventReceiverDefinition sPEventReceiverDefinition = sperdcol[num];
			if (sPEventReceiverDefinition.Name == name && sPEventReceiverDefinition.Type == type)
			{
				sPEventReceiverDefinition.Delete();
			}
		}
	}

	internal static SPEventReceiverDefinition GetEventHandler(SPEventReceiverDefinitionCollection sperdcol, string name, SPEventReceiverType type)
	{
		return CommonUtilities.GetEventHandler(sperdcol, name, type);
	}

	internal static SPField EnsureSetupListField(SPList list, string strField, string strFieldXml, bool fAddToDefaultView, SPAddFieldOptions fldopt)
	{
		SPField sPField = null;
		try
		{
			sPField = list.Fields[strField];
		}
		catch (ArgumentException)
		{
		}
		if (sPField == null)
		{
			list.Fields.AddFieldAsXml(strFieldXml, fAddToDefaultView, fldopt);
			sPField = list.Fields.GetFieldByInternalName(strField);
		}
		return sPField;
	}

	internal static SPField EnsureSetupListField(SPList list, string strField, string strDescription, SPFieldType type, bool fRequired, bool fReadOnly, bool fSealed, string strDefaultValue)
	{
		ULS.SendTraceTag(1953855600u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Adding Field as xml.  List={0}, Field={1}", list.ID.ToString(), strField);
		SPField sPField = null;
		try
		{
			sPField = list.Fields[strField];
		}
		catch (ArgumentException)
		{
		}
		if (sPField == null)
		{
			list.Fields.Add(strField, type, bRequired: false);
		}
		sPField = list.Fields[strField];
		sPField.Required = fRequired;
		sPField.ReadOnlyField = fReadOnly;
		if (!string.IsNullOrEmpty(strDescription))
		{
			sPField.Description = strDescription;
		}
		if (!string.IsNullOrEmpty(strDefaultValue))
		{
			sPField.DefaultValue = strDefaultValue;
		}
		if (fSealed)
		{
			EnsureSetupListFieldAttribute(sPField, "Sealed", "TRUE");
		}
		sPField.Update();
		return sPField;
	}

	internal static SPField AddFieldAsXml(SPContentType ct, string id, string displayName, string xmlDefinition, bool bDefaultView, SPAddFieldOptions ops)
	{
		ULS.SendTraceTag(1953855601u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Adding Field as xml.  Content type={0}, Field ID={1}, Field Name={2}", ct.Name, id, displayName);
		Guid id2 = new Guid(id);
		SPFieldCollection sPFieldCollection = ((ct.ParentList == null) ? ct.ParentWeb.Fields : ct.ParentList.Fields);
		SPField sPField = null;
		try
		{
			sPField = sPFieldCollection[id2];
		}
		catch (ArgumentException)
		{
			string strName = sPFieldCollection.AddFieldAsXml(xmlDefinition, bDefaultView, ops);
			sPField = sPFieldCollection.GetFieldByInternalName(strName);
			if (!displayName.StartsWith("$Resources:", StringComparison.OrdinalIgnoreCase))
			{
				sPField.Title = displayName;
			}
			else
			{
				sPField.Title = SPUtility.GetLocalizedString(displayName, null, (uint)Thread.CurrentThread.CurrentUICulture.LCID);
			}
			sPField.Update();
		}
		try
		{
			ct.FieldLinks.Add(new SPFieldLink(sPField));
		}
		catch (SPException)
		{
		}
		catch (ArgumentNullException)
		{
		}
		return sPField;
	}

	internal static void EnsureSetupListFieldAttribute(SPField spfld, string strAttribute, string strValue)
	{
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(spfld.SchemaXml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlAttribute xmlAttribute = (XmlAttribute)xmlDocument.DocumentElement.Attributes.GetNamedItem(strAttribute);
		if (xmlAttribute == null)
		{
			xmlAttribute = xmlDocument.CreateAttribute(strAttribute);
			xmlDocument.DocumentElement.Attributes.Append(xmlAttribute);
		}
		xmlAttribute.Value = strValue;
		spfld.SchemaXml = xmlDocument.InnerXml;
	}

	internal static SPField EnsureSetupListField(SPContentType ct, string strDisplayName, string strInternalName, Guid guidFieldId, string strDescription, SPFieldType type, bool fRequired, bool fReadOnly, bool fSealed)
	{
		return EnsureSetupListField(ct, strDisplayName, strInternalName, guidFieldId, strDescription, type, fRequired, fReadOnly, fSealed, fHidden: false, fClientHidden: false, null);
	}

	internal static SPField EnsureSetupListField(SPContentType ct, string strDisplayName, string strInternalName, Guid guidFieldId, string strDescription, SPFieldType type, bool fRequired, bool fReadOnly, bool fSealed, bool fHidden, bool fClientHidden, string strAdditionalAttributes)
	{
		ULS.SendTraceTag(1953855602u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Verbose, "Creating field named={0}.", strDisplayName);
		return AddFieldAsXml(ct, guidFieldId.ToString(), strDisplayName, string.Format(CultureInfo.InvariantCulture, "<Field ID=\"{0}\" Type=\"{1}\" DisplayName=\"{2}\" Name=\"{3}\" Required=\"{4}\" ReadOnly=\"{5}\" Sealed=\"{6}\" Description=\"{7}\" {8} {9} {10}/>", guidFieldId.ToString(), StringFromSPFieldType(type), SPEncode.HtmlEncode(strDisplayName), SPEncode.HtmlEncode(strInternalName), fRequired ? "TRUE" : "FALSE", fReadOnly ? "TRUE" : "FALSE", fSealed ? "TRUE" : "FALSE", SPEncode.HtmlEncode(strDescription), fHidden ? "Hidden=\"TRUE\"" : "", fClientHidden ? "ShowInNewForm=\"FALSE\" ShowInEditForm=\"FALSE\" ShowInFileDlg=\"FALSE\" " : "", (!string.IsNullOrEmpty(strAdditionalAttributes)) ? strAdditionalAttributes : ""), bDefaultView: false, SPAddFieldOptions.AddFieldInternalNameHint);
	}

	internal static string StringFromSPFieldType(SPFieldType type)
	{
		return type.ToString();
	}

	internal static Guid GuidFromString(string guidString)
	{
		if (string.IsNullOrEmpty(guidString))
		{
			return Guid.Empty;
		}
		Guid empty = Guid.Empty;
		try
		{
			return new Guid(guidString);
		}
		catch (FormatException)
		{
			return Guid.Empty;
		}
	}

	internal static string ConvertUserLoginFromWinClassicToClaims(string loginName, bool isLocalWebAppClaims)
	{
		string text = loginName;
		if (text != "SHAREPOINT\\system")
		{
			bool flag = SPClaimProviderManager.IsEncodedClaim(loginName);
			if (isLocalWebAppClaims && !flag)
			{
				try
				{
					text = SPClaimProviderManager.Local.ConvertIdentifierToClaim(loginName, SPIdentifierTypes.WindowsSamAccountName).ToEncodedString();
				}
				catch (ArgumentException ex)
				{
					ULS.SendTraceTag(1735157297u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "ArgumentException {0} possibly because Send To from a source with authentication type not configured on destination. Value {1}", ex.Message, loginName);
				}
			}
		}
		return text;
	}

	internal static string ResetLookupFieldValue(string fieldValue, bool isTaxonomyField, bool? isDestWebAppClaims)
	{
		string empty = string.Empty;
		if (string.IsNullOrEmpty(fieldValue))
		{
			return empty;
		}
		int num = fieldValue.IndexOf(LookUpFieldDelimiter, StringComparison.OrdinalIgnoreCase);
		if (num >= 0)
		{
			string text = fieldValue.Substring(num, fieldValue.Length - num);
			if (!isTaxonomyField && isDestWebAppClaims.HasValue && isDestWebAppClaims.Value)
			{
				text = text.Substring(LookUpFieldDelimiter.Length);
				text = ConvertUserLoginFromWinClassicToClaims(text, isDestWebAppClaims.Value);
				text = LookUpFieldDelimiter + text;
			}
			return "-1" + text;
		}
		string text2 = fieldValue;
		if (!isTaxonomyField && isDestWebAppClaims.HasValue && isDestWebAppClaims.Value)
		{
			text2 = ConvertUserLoginFromWinClassicToClaims(text2, isDestWebAppClaims.Value);
		}
		return "-1" + LookUpFieldDelimiter + text2;
	}

	internal static string ResetMultiLookupValue(string fieldValue, bool isTaxonomyField, bool? isDestWebAppClaims)
	{
		if (string.IsNullOrEmpty(fieldValue))
		{
			return string.Empty;
		}
		string[] array = null;
		StringBuilder stringBuilder = new StringBuilder();
		if (isTaxonomyField)
		{
			char[] separator = new char[1] { TaxonomyField.TaxonomyMultipleTermDelimiter };
			array = fieldValue.Split(separator, StringSplitOptions.RemoveEmptyEntries);
			bool flag = true;
			string[] array2 = array;
			foreach (string fieldValue2 in array2)
			{
				if (flag)
				{
					flag = false;
				}
				else
				{
					stringBuilder.Append(LookUpFieldDelimiter);
				}
				stringBuilder.Append(ResetLookupFieldValue(fieldValue2, isTaxonomyField: true, isDestWebAppClaims));
			}
		}
		else
		{
			int num = fieldValue.IndexOf(LookUpFieldDelimiter, StringComparison.OrdinalIgnoreCase);
			if (num < 0)
			{
				return string.Empty;
			}
			array = fieldValue.Split(LookUpFieldDelimiters, StringSplitOptions.None);
			if (array.Length % 2 != 0)
			{
				return string.Empty;
			}
			for (int j = 1; j < array.Length; j += 2)
			{
				if (j > 1)
				{
					stringBuilder.Append(LookUpFieldDelimiter);
				}
				string text = array[j];
				if (isDestWebAppClaims.HasValue && isDestWebAppClaims.Value)
				{
					text = ConvertUserLoginFromWinClassicToClaims(text, isDestWebAppClaims.Value);
				}
				stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "-1{0}{1}", new object[2] { LookUpFieldDelimiter, text });
			}
		}
		return stringBuilder.ToString();
	}

	internal static bool SetFieldValueOnItem(SPListItem item, SPField field, string value)
	{
		return SetFieldValueOnItem(item, field, value, null);
	}

	internal static bool SetFieldValueOnItem(SPListItem item, SPField field, string value, bool? isDestWebAppClaims)
	{
		Guid id = field.Id;
		switch (field.TypeAsString)
		{
		case "Computed":
			return false;
		case "DateTime":
			if (string.Compare(value, "[Today]", StringComparison.OrdinalIgnoreCase) == 0)
			{
				SPWeb web = item.Web;
				SPTimeZone timeZone = SPContext.GetContext(web).RegionalSettings.TimeZone;
				DateTime dateTime = timeZone.UTCToLocalTime(DateTime.UtcNow);
				item[id] = new DateTime(dateTime.Year, dateTime.Month, dateTime.Day, dateTime.Hour, 0, 0, new GregorianCalendar());
				break;
			}
			try
			{
				DateTime date = SPUtility.CreateSystemDateTimeFromXmlDataDateTimeFormat(value);
				SPWeb web2 = item.Web;
				SPTimeZone timeZone2 = SPContext.GetContext(web2).RegionalSettings.TimeZone;
				item[id] = timeZone2.UTCToLocalTime(date);
			}
			catch (FormatException)
			{
				item[id] = null;
			}
			break;
		case "TaxonomyFieldType":
		{
			TaxonomyField taxonomyField = field as TaxonomyField;
			TaxonomyFieldValue taxValue = new TaxonomyFieldValue(value, taxonomyField);
			taxonomyField.SetFieldValue(item, taxValue);
			break;
		}
		case "TaxonomyFieldTypeMulti":
		{
			TaxonomyField taxonomyField2 = field as TaxonomyField;
			TaxonomyFieldValueCollection taxValueCollection = new TaxonomyFieldValueCollection(value, taxonomyField2);
			taxonomyField2.SetFieldValue(item, taxValueCollection);
			break;
		}
		case "Choice":
		case "Text":
		case "MultiChoice":
		case "Currency":
		case "Number":
		case "Boolean":
		case "Note":
			item[id] = field.GetFieldValue(value);
			break;
		case "Lookup":
		case "LookupMulti":
			return false;
		case "User":
		case "UserMulti":
		{
			SPFieldLookup sPFieldLookup = field as SPFieldLookup;
			value = ((!sPFieldLookup.AllowMultipleValues) ? ResetLookupFieldValue(value, isTaxonomyField: false, isDestWebAppClaims) : ResetMultiLookupValue(value, isTaxonomyField: false, isDestWebAppClaims));
			item[id] = field.GetFieldValue(value);
			break;
		}
		default:
			item[id] = field.GetFieldValue(value);
			break;
		}
		return true;
	}

	internal static void EnsureSiteUsers(SPListItem item)
	{
		using (new SPMonitoredScope("Initialize web.SiteUsers - 1 RT", 2147483647u, new SPSqlQueryCounter(1)))
		{
			if (item.Web.SiteUsers.Count == 0)
			{
				ULS.SendTraceTag(1735157298u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.VerboseEx, "SiteUsers is zero for web {0}", item.Web.ServerRelativeUrl);
			}
		}
	}

	internal static string GetFieldValueAsString(SPListItem item, SPField fld, bool dropSharePointGroups)
	{
		if (item == null || fld == null)
		{
			return string.Empty;
		}
		SPFieldType type = fld.Type;
		object obj = null;
		try
		{
			obj = item[fld.Id];
		}
		catch (ArgumentException ex)
		{
			if (fld.Type != SPFieldType.Lookup)
			{
				throw;
			}
			ULS.SendTraceTag(1681352054u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "ArgumentException {0} possibly because look up for field {1} was deleted. Field Schema: {2}", ex.Message, fld.Title, fld.SchemaXml);
		}
		if (obj == null)
		{
			return string.Empty;
		}
		switch (type)
		{
		case SPFieldType.DateTime:
		{
			DateTime dateTime = (DateTime)obj;
			if (dateTime.Kind == DateTimeKind.Utc)
			{
				return dateTime.ToString("r", DateTimeFormatInfo.InvariantInfo);
			}
			return dateTime.ToUniversalTime().ToString("r", DateTimeFormatInfo.InvariantInfo);
		}
		case SPFieldType.User:
			return GetUserFieldValueByLoginName(fld, item, dropSharePointGroups);
		default:
			return obj.ToString();
		}
	}

	internal static string GetUserFieldValueByLoginName(SPField fld, SPListItem item, bool dropSharePointGroups)
	{
		if (fld == null || item == null || fld.Type != SPFieldType.User)
		{
			return string.Empty;
		}
		object obj = item[fld.Id];
		StringBuilder stringBuilder = new StringBuilder(1024);
		SPFieldUser sPFieldUser = (SPFieldUser)fld;
		if (sPFieldUser.AllowMultipleValues)
		{
			SPFieldUserValueCollection sPFieldUserValueCollection = (SPFieldUserValueCollection)obj;
			foreach (SPFieldUserValue item2 in sPFieldUserValueCollection)
			{
				if (item2.User == null)
				{
					if (!dropSharePointGroups)
					{
						if (stringBuilder.Length != 0)
						{
							stringBuilder.Append(LookUpFieldDelimiter);
						}
						stringBuilder.Append(item2.ToString());
					}
				}
				else
				{
					if (stringBuilder.Length != 0)
					{
						stringBuilder.Append(LookUpFieldDelimiter);
					}
					stringBuilder.Append(item2.LookupId.ToString(CultureInfo.InvariantCulture));
					stringBuilder.Append(LookUpFieldDelimiter);
					stringBuilder.Append(item2.User.LoginName);
				}
			}
		}
		else
		{
			string text = obj.ToString();
			if (string.IsNullOrEmpty(text))
			{
				return text;
			}
			SPFieldUserValue sPFieldUserValue = new SPFieldUserValue(item.Web, text);
			if (sPFieldUserValue.User == null)
			{
				if (!dropSharePointGroups)
				{
					stringBuilder.Append(sPFieldUserValue.ToString());
				}
			}
			else
			{
				stringBuilder.Append(sPFieldUserValue.LookupId.ToString(CultureInfo.InvariantCulture));
				stringBuilder.Append(LookUpFieldDelimiter);
				stringBuilder.Append(sPFieldUserValue.User.LoginName);
			}
		}
		return stringBuilder.ToString();
	}

	private static SearchServiceApplicationProxy GetSearchApplicationProxy(SPServiceContext serviceContext)
	{
		if (serviceContext != null)
		{
			return serviceContext.GetDefaultProxy(typeof(SearchServiceApplicationProxy)) as SearchServiceApplicationProxy;
		}
		return null;
	}

	internal static SearchServiceApplicationProxy GetSearchApplicationProxy(SPSite site)
	{
		return GetSearchApplicationProxy(site, shouldThrow: false);
	}

	internal static SearchServiceApplicationProxy GetSearchApplicationProxy(SPSite site, bool shouldThrow)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		try
		{
			SPServiceContext context = SPServiceContext.GetContext(site);
			return GetSearchApplicationProxy(context);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(963797298u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.High, "Exception while getting search service application proxy for site {2}: {0} {1}", ex.Message, ex.StackTrace, site.Url);
			if (shouldThrow)
			{
				throw;
			}
		}
		return null;
	}

	internal static bool CheckIfListContains(string strQuery, SPList list, SPFolder folder, bool fRecursive, bool overrideThrottling)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.Folder = folder;
		sPQuery.RowLimit = 1u;
		sPQuery.Query = strQuery;
		if (fRecursive)
		{
			sPQuery.ViewAttributes = "Scope=\"RecursiveAll\"";
		}
		sPQuery.ViewFields = "<FieldRef Name=\"ID\"/>";
		sPQuery.ViewFieldsOnly = true;
		if (overrideThrottling)
		{
			sPQuery.QueryThrottleMode = SPQueryThrottleOption.Override;
		}
		SPListItemCollection items = list.GetItems(sPQuery);
		return items.Count > 0;
	}

	public static bool CheckIfListContains(string strQuery, SPList list, SPFolder folder, bool fRecursive)
	{
		return CheckIfListContains(strQuery, list, folder, fRecursive, overrideThrottling: false);
	}

	public static bool CheckIfListContainsEx(string strQuery, SPList list, SPFolder folder, bool fRecursive, bool fDefaultOnThrottle)
	{
		return CheckIfListContainsEx(strQuery, list, folder, fRecursive, fDefaultOnThrottle, overrideThrottling: false);
	}

	public static bool CheckIfListContainsEx(string strQuery, SPList list, SPFolder folder, bool fRecursive, bool fDefaultOnThrottle, bool overrideThrottling)
	{
		try
		{
			return CheckIfListContains(strQuery, list, folder, fRecursive, overrideThrottling);
		}
		catch (SPQueryThrottledException)
		{
			ULS.SendTraceTag(1701538872u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Defaulting to {2} because we can't determine for certain if list {0} contains items that match a throttled query: {1}", list.Title, strQuery, fDefaultOnThrottle.ToString());
			return fDefaultOnThrottle;
		}
	}

	public static bool IsTaxonomyField(SPField field)
	{
		if (field == null)
		{
			return false;
		}
		string typeAsString = field.TypeAsString;
		if (string.IsNullOrEmpty(typeAsString))
		{
			return false;
		}
		if (!(typeAsString == "TaxonomyFieldType"))
		{
			return typeAsString == "TaxonomyFieldTypeMulti";
		}
		return true;
	}

	internal static void RemoveQuickLaunchHeadings(SPWeb web, SPQuickLaunchHeading[] headings)
	{
		SPNavigationNode sPNavigationNode = null;
		for (int i = 0; i < headings.Length; i++)
		{
			web.Navigation.GetNodeById((int)headings[i])?.Delete();
		}
	}

	internal static ICollection<SPOfficialFileHost> GetOfficialFileHosts(SPSite site)
	{
		List<SPOfficialFileHost> list = new List<SPOfficialFileHost>();
		ICollection<SPOfficialFileHost> officialFileHosts = site.WebApplication.OfficialFileHosts;
		if (officialFileHosts != null && officialFileHosts.Count > 0)
		{
			foreach (SPOfficialFileHost item in officialFileHosts)
			{
				list.Add(item);
			}
		}
		if (site.SiteSubscription != null)
		{
			officialFileHosts = SubscriptionSendToConnectionsCache.GetCachedSiteSubscriptionConnections(site.SiteSubscription.Id);
			if (officialFileHosts != null && officialFileHosts.Count > 0)
			{
				foreach (SPOfficialFileHost item2 in officialFileHosts)
				{
					list.Add(item2);
				}
			}
		}
		return list;
	}

	internal static ICollection<SPOfficialFileHost> GetOfficialFileHostsWithoutCache(SPSite site)
	{
		List<SPOfficialFileHost> list = new List<SPOfficialFileHost>();
		ICollection<SPOfficialFileHost> officialFileHosts = site.WebApplication.OfficialFileHosts;
		if (officialFileHosts != null && officialFileHosts.Count > 0)
		{
			foreach (SPOfficialFileHost item in officialFileHosts)
			{
				list.Add(item);
			}
		}
		if (site.SiteSubscription != null)
		{
			officialFileHosts = SubscriptionSendToConnectionsCache.GetSiteSubscriptionConnections(site.SiteSubscription.Id);
			if (officialFileHosts != null && officialFileHosts.Count > 0)
			{
				foreach (SPOfficialFileHost item2 in officialFileHosts)
				{
					list.Add(item2);
				}
			}
		}
		return list;
	}

	public static bool TryParseInt(string str, out int value)
	{
		return int.TryParse(str, NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
	}

	internal static void UpdateWebWithACPPermissions(SPWeb web)
	{
		using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.AddAndCustomizePages))
		{
			web.Update();
		}
	}

	internal static void ApproveFolderIfListRequires(SPList list, SPFolder folder)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (folder == null)
		{
			throw new ArgumentNullException("folder");
		}
		if (folder.Item == null)
		{
			throw new ArgumentNullException("folder");
		}
		SPListItem item = folder.Item;
		if (list.EnableModeration)
		{
			item.ModerationInformation.Status = SPModerationStatusType.Approved;
			item.Update();
		}
	}

	internal static void ApproveFileIfListRequires(SPList list, SPFile file)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (file == null)
		{
			throw new ArgumentNullException("file");
		}
		if (list.EnableModeration)
		{
			file.Approve(string.Empty);
		}
	}

	internal static void CheckInFile(SPFile file)
	{
		if (file == null)
		{
			throw new ArgumentNullException("file");
		}
		if (file.CheckOutType != SPFile.SPCheckOutType.None)
		{
			file.CheckIn(string.Empty, SPCheckinType.MajorCheckIn);
		}
	}

	internal static void SetItemNoCrawl(SPListItem item, bool value, bool updateItem)
	{
		if (item != null && item.Fields.Contains(SPBuiltInFieldId.NoCrawl))
		{
			item[SPBuiltInFieldId.NoCrawl] = value;
			if (updateItem)
			{
				item.Update();
			}
		}
	}

	internal static void LoadXmlString(XmlDocument xmldoc, string strXml)
	{
		if (xmldoc == null)
		{
			throw new ArgumentNullException("xmldoc");
		}
		using StringReader input = new StringReader(strXml);
		using XmlTextReader xmlTextReader = new XmlTextReader(input);
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		xmldoc.Load(xmlTextReader);
	}

	internal static void LoadXmlStream(XmlDocument xmldoc, Stream input)
	{
		if (xmldoc == null)
		{
			throw new ArgumentNullException("xmldoc");
		}
		using XmlTextReader xmlTextReader = new XmlTextReader(input);
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		xmldoc.Load(xmlTextReader);
	}

	internal static string GetVersionedLayoutsImageSource(string fileName)
	{
		return SPUtility.GetImageUrlWithRevision(CommonUtilities.EnsureUrlStartsWithSlash(SPUrlUtility.CombineUrl(SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "images"), fileName)));
	}

	internal static string CreateFieldXml(string displayName, string description, string staticName, string internalName, Guid fieldGuid, string type)
	{
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("Field");
		xmlElement.SetAttribute("Type", type);
		xmlElement.SetAttribute("DisplayName", displayName);
		xmlElement.SetAttribute("Description", description);
		xmlElement.SetAttribute("StaticName", staticName);
		xmlElement.SetAttribute("Name", internalName);
		xmlElement.SetAttribute("ID", fieldGuid.ToString("D"));
		return xmlElement.OuterXml;
	}
}

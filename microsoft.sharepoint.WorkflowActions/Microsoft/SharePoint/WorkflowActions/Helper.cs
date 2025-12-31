#define DEBUG
using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Workflow.ComponentModel;
using System.Workflow.Runtime;
using System.Workflow.Runtime.Hosting;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>The members of the Helper class are used by Windows SharePoint Services 3.0 to provide functionality to declarative, code-free, rules-based workflow editors such as Microsoft Office SharePoint Designer 2007.</summary>
public class Helper
{
	private enum ToExtract
	{
		ID,
		Data,
		All
	}

	private const string MultiSep = ";#";

	private const string strModerationStatus = "_ModerationStatus";

	private const string strModerationComments = "_ModerationComments";

	internal const string CHOICE_DELIMITER = ";#";

	private const int INT_E_CHECKOUT_REQUIRED = -2147024738;

	private const int TP_E_VERSIONCONFLICT = -2130575339;

	private const int TP_E_DOCUMENTLOCKED = -2130575306;

	private const int INT_E_CHECKED_OUT = -2130245362;

	private const int TP_E_INVALIDTEXTVALUE = -2130575336;

	private static string[] SplitMultiAndExtract(WorkflowContext context, object val, ToExtract toExtract)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (!(val is string text))
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		string[] array = text.Split(new string[1] { ";#" }, StringSplitOptions.RemoveEmptyEntries);
		if (toExtract == ToExtract.All)
		{
			return array;
		}
		if (array.Length % 2 != 0)
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		int num = array.Length / 2;
		string[] array2 = new string[num];
		for (int i = 0; i < num; i++)
		{
			array2[i] = array[i * 2 + ((toExtract != ToExtract.ID) ? 1 : 0)];
		}
		return array2;
	}

	private static string SplitIdDataPairAndExtract(WorkflowContext context, object val, ToExtract extract)
	{
		if (!(val is string text))
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		string[] array = text.Split(new string[1] { ";#" }, StringSplitOptions.RemoveEmptyEntries);
		if (array.Length != 2)
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		return array[(extract != ToExtract.ID) ? 1 : 0];
	}

	public static DateTime LookupColumnDataOnlyAsDateTime(WorkflowContext context, object val)
	{
		if (!DateTime.TryParse(SplitIdDataPairAndExtract(context, val, ToExtract.Data), CurrentCulture(context), DateTimeStyles.None, out var result))
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		DateTime.SpecifyKind(result, DateTimeKind.Local);
		return result;
	}

	public static double LookupColumnDataOnlyAsDouble(WorkflowContext context, object val)
	{
		if (!double.TryParse(SplitIdDataPairAndExtract(context, val, ToExtract.Data), NumberStyles.Any, CurrentCulture(context), out var result))
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		return result;
	}

	public static string LookupColumnDataOnlyAsString(WorkflowContext context, object val)
	{
		return SplitIdDataPairAndExtract(context, val, ToExtract.Data);
	}

	public static SPItemKey LookupColumnDataOnlyAsId(WorkflowContext context, object val)
	{
		string text = SplitIdDataPairAndExtract(context, val, ToExtract.Data);
		if (!int.TryParse(text, NumberStyles.Any, CurrentCulture(context), out var result))
		{
			return new SPItemKey(text);
		}
		return new SPItemKey(result);
	}

	public static int LookupColumnDataOnlyAsInteger(WorkflowContext context, object val)
	{
		string s = SplitIdDataPairAndExtract(context, val, ToExtract.Data);
		if (!int.TryParse(s, NumberStyles.Any, CurrentCulture(context), out var result))
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		return result;
	}

	public static SPItemKey LookupIdOnly(WorkflowContext context, object val)
	{
		string text = SplitIdDataPairAndExtract(context, val, ToExtract.ID);
		if (!int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var result))
		{
			return new SPItemKey(text);
		}
		return new SPItemKey(result);
	}

	public static int LookupIdOnlyAsInteger(WorkflowContext context, object val)
	{
		string s = SplitIdDataPairAndExtract(context, val, ToExtract.ID);
		if (!int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out var result))
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		return result;
	}

	public static string MultiLookupColumnDataOnly(WorkflowContext context, object val)
	{
		return string.Join(",", SplitMultiAndExtract(context, val, ToExtract.Data));
	}

	public static string MultiLookupIdOnly(WorkflowContext context, object val)
	{
		return string.Join(",", SplitMultiAndExtract(context, val, ToExtract.ID));
	}

	public static string MultiChoiceCommaSeperated(WorkflowContext context, object val)
	{
		return string.Join(",", SplitMultiAndExtract(context, val, ToExtract.All));
	}

	public static string NoteAsPlainText(WorkflowContext context, object val)
	{
		string text = val as string;
		if (!string.IsNullOrEmpty(text))
		{
			return new Regex("<[^>]+>").Replace(text, "");
		}
		return string.Empty;
	}

	public static string URLAsDescriptionText(WorkflowContext context, object val)
	{
		if (val is string text)
		{
			int num = text.IndexOf(',');
			if (num >= 0 && num + 2 < text.Length)
			{
				return text.Substring(num + 2);
			}
		}
		return "";
	}

	public static string URLAsURLText(WorkflowContext context, object val)
	{
		if (val is string text)
		{
			int length = text.IndexOf(',');
			return text.Substring(0, length);
		}
		return "";
	}

	public static int UserIDAsInteger(WorkflowContext context, object val)
	{
		if (Contact.IsPersonXml(val))
		{
			return Contact.GetPrincipalIdFromPersonXml(val as string, context.Web);
		}
		return GetUserId(context, val);
	}

	public static double UserIDAsNumber(WorkflowContext context, object val)
	{
		if (Contact.IsPersonXml(val))
		{
			return Contact.GetPrincipalIdFromPersonXml(val as string, context.Web);
		}
		return GetUserId(context, val);
	}

	public static string UserIDAsText(WorkflowContext context, object val)
	{
		if (Contact.IsPersonXml(val))
		{
			return Contact.GetPrincipalIdFromPersonXml(val as string, context.Web).ToString();
		}
		return GetUserId(context, val).ToString();
	}

	public static string DisplayNameAsText(WorkflowContext context, object val)
	{
		if (Contact.IsPersonXml(val))
		{
			Contact[] array = Contact.ToContacts(val as string, context.Web);
			if (array.Length > 0 && array[0] != null)
			{
				return array[0].DisplayName;
			}
			return string.Empty;
		}
		return ResolveToDisplayName(context, val);
	}

	public static string LoginNameAsText(WorkflowContext context, object val)
	{
		if (Contact.IsPersonXml(val))
		{
			Contact[] array = Contact.ToContacts(val as string, context.Web);
			if (array.Length > 0 && array[0] != null)
			{
				return array[0].LoginName;
			}
			return string.Empty;
		}
		return (val != null) ? EnsureLooksLikeLoginName(val) : string.Empty;
	}

	public static string EmailAddressAsText(WorkflowContext context, object val)
	{
		if (Contact.IsPersonXml(val))
		{
			Contact[] array = Contact.ToContacts(val as string, context.Web);
			if (array.Length > 0 && array[0] != null)
			{
				return array[0].EmailAddress;
			}
			return string.Empty;
		}
		return (val != null) ? ResolveToEmailName(context, EnsureLooksLikeLoginName(val)) : string.Empty;
	}

	private static Contact[] SplitMultiUserToObjects(WorkflowContext context, object val)
	{
		if (Contact.IsPersonXml(val))
		{
			return Contact.ToContacts((string)val, context.Web);
		}
		string[] array = SplitMultiAndExtract(context, val, ToExtract.All);
		if (array.Length % 2 != 0)
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		List<Contact> list = new List<Contact>();
		int num = array.Length / 2;
		for (int i = 0; i < num; i++)
		{
			int result = -1;
			if (!int.TryParse(array[i * 2], NumberStyles.Integer, CultureInfo.InvariantCulture, out result))
			{
				throw new CoercionException(context, "CoercionIncorrectFormat");
			}
			if (result != 0)
			{
				Contact contact = null;
				if (result == context.SUSite.SystemAccount.ID)
				{
					contact = Contact.FromPrincipal(context.SUSite.SystemAccount);
				}
				else if (result > 0)
				{
					contact = Contact.FromPrincipalID(result, context.Web);
				}
				else if (result == -1)
				{
					contact = Contact.FromName(array[i * 2 + 1], context.Web);
				}
				if (contact != null)
				{
					list.Add(contact);
				}
			}
		}
		return list.ToArray();
	}

	public static string MultiUserIDSemicolon(WorkflowContext context, object val)
	{
		if (Contact.IsPersonXml(val))
		{
			Contact[] array = SplitMultiUserToObjects(context, val);
			string[] array2 = new string[array.Length];
			for (int i = 0; i < array.Length; i++)
			{
				array2[i] = ((array[i] != null) ? array[i].PrincipalID.ToString() : string.Empty);
			}
			return string.Join(";", array2);
		}
		return string.Join(";", SplitMultiAndExtract(context, val, ToExtract.ID));
	}

	public static string MultiDisplayNameSemicolon(WorkflowContext context, object val)
	{
		Contact[] array = SplitMultiUserToObjects(context, val);
		string[] array2 = new string[array.Length];
		for (int i = 0; i < array.Length; i++)
		{
			array2[i] = ((array[i] != null) ? array[i].DisplayName : string.Empty);
		}
		return string.Join(";", array2);
	}

	public static string MultiLoginNameSemicolon(WorkflowContext context, object val)
	{
		Contact[] array = SplitMultiUserToObjects(context, val);
		string[] array2 = new string[array.Length];
		for (int i = 0; i < array.Length; i++)
		{
			array2[i] = ((array[i] != null) ? array[i].LoginName : string.Empty);
		}
		return string.Join(";", array2);
	}

	public static string MultiEmailAddressSemicolon(WorkflowContext context, object val)
	{
		Contact[] array = SplitMultiUserToObjects(context, val);
		bool flag = false;
		bool flag2 = false;
		StringBuilder stringBuilder = new StringBuilder();
		string[] array2 = new string[array.Length];
		for (int i = 0; i < array.Length; i++)
		{
			array2[i] = ((array[i] != null) ? array[i].EmailAddress : string.Empty);
			if (array[i] == null)
			{
				flag2 = true;
			}
			else if (string.IsNullOrEmpty(array2[i]))
			{
				string value = array[i].LoginName;
				if (string.IsNullOrEmpty(value))
				{
					value = array[i].DisplayName;
				}
				if (flag)
				{
					stringBuilder.Append(", ");
				}
				stringBuilder.Append(value);
				flag = true;
			}
		}
		if (flag || flag2)
		{
			string msg = SR.GetString(CurrentUICulture(context), "MultiEmailAddressSemicolonCoercionWarningLog");
			LogCoercionWarningToHistoryList(context, msg);
			if (flag2)
			{
				ULS.SendTraceTag(1681340728u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Coercion (MultiEmailAddressSemicolon) warning: Failed to resolve user or group");
			}
			if (flag)
			{
				ULS.SendTraceTag(1681340729u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Coercion (MultiEmailAddressSemicolon) warning: E-mail address not found for " + stringBuilder.ToString());
			}
		}
		return string.Join(";", array2);
	}

	private static DateTime AsDateForCoercion(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (val is DateTime)
		{
			return ConvertDateTimeToLocal(context, (DateTime)val);
		}
		throw new CoercionException(context, "CoercionIncorrectFormat");
	}

	public static string DateTimeToStringShortDate(WorkflowContext context, object val)
	{
		try
		{
			return AsDateForCoercion(context, val).ToString(CurrentCulture(context).DateTimeFormat.ShortDatePattern, CurrentCulture(context));
		}
		catch (ArgumentOutOfRangeException)
		{
			return AsDateForCoercion(context, val).ToString(CurrentCulture(context));
		}
	}

	public static string DateTimeToStringLongDate(WorkflowContext context, object val)
	{
		try
		{
			return AsDateForCoercion(context, val).ToString(CurrentCulture(context).DateTimeFormat.LongDatePattern, CurrentCulture(context));
		}
		catch (ArgumentOutOfRangeException)
		{
			return AsDateForCoercion(context, val).ToString(CurrentCulture(context));
		}
	}

	public static string DateTimeToStringShortTime(WorkflowContext context, object val)
	{
		return AsDateForCoercion(context, val).ToString(CurrentCulture(context).DateTimeFormat.ShortTimePattern, CurrentCulture(context));
	}

	public static string DateTimeToStringLongTime(WorkflowContext context, object val)
	{
		return AsDateForCoercion(context, val).ToString(CurrentCulture(context).DateTimeFormat.LongTimePattern, CurrentCulture(context));
	}

	public static string DateTimeToStringISO(WorkflowContext context, object val)
	{
		return SPUtility.CreateISO8601DateTimeFromSystemDateTime(ConvertDateTimeToUtc(context, AsDateForCoercion(context, val)));
	}

	private static double AsDoubleForCoercion(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (val is double)
		{
			return (double)val;
		}
		throw new CoercionException(context, "CoercionIncorrectFormat");
	}

	public static string FormattedCurrency(WorkflowContext context, object val)
	{
		return AsDoubleForCoercion(context, val).ToString("C", CurrentCulture(context));
	}

	public static DateTime SecondsDoubleToDateTime(WorkflowContext context, object val)
	{
		return DoubleToDateTimeAsSecondsExceptNull(context, val);
	}

	public static DateTime SecondsInt32ToDateTime(WorkflowContext context, object val)
	{
		return Int32ToDateTimeAsSecondsExceptNull(context, val);
	}

	public static DateTime SecondsInt64ToDateTime(WorkflowContext context, object val)
	{
		return Int64ToDateTimeAsSecondsExceptNull(context, val);
	}

	public static double DateTimeToSecondsDouble(WorkflowContext context, object val)
	{
		return DateTimeToDoubleAsSecondsExceptNull(context, val);
	}

	public static int DateTimeToSecondsInt32(WorkflowContext context, object val)
	{
		return DateTimeToInt32AsSecondsExceptNull(context, val);
	}

	public static int UseItemId(WorkflowContext context, object val)
	{
		return AsSPItemKeyExceptNullNoConvert(context, val).Id;
	}

	public static string UseItemKey(WorkflowContext context, object val)
	{
		return AsSPItemKeyExceptNullNoConvert(context, val).Key;
	}

	public static bool AsDNBoolean(WorkflowContext context, object val)
	{
		return IsNotNullZeroEmptyFalse(context, val);
	}

	public static DateTime AsDNDateTime(WorkflowContext context, object val)
	{
		return ToDateTime(context, val);
	}

	public static double AsDNDouble(WorkflowContext context, object val)
	{
		return ToDouble(context, val);
	}

	public static int AsDNInt32(WorkflowContext context, object val)
	{
		return ToInt32(context, val);
	}

	public static SPItemKey AsDNSPItemKey(WorkflowContext context, object val)
	{
		return ToSPItemKey(context, val);
	}

	public static string AsDNString(WorkflowContext context, object val)
	{
		return ToString(context, val);
	}

	internal static void LogCoercionWarningToHistoryList(WorkflowContext context, string msg)
	{
		if (context == null || string.IsNullOrEmpty(msg))
		{
			throw new ArgumentException();
		}
		LogError(context, string.Empty, string.Format(CurrentCulture(context), SR.GetString(CurrentUICulture(context), "CoercionWarningLogFormat"), new object[1] { msg }));
	}

	internal static void CopyListItem(IListItemService hostInterface, WorkflowContext __Context, string ListId, string ToListId, SPItemKey ListItem, bool Overwrite)
	{
		Guid listGuid = GetListGuid(__Context, ListId);
		Guid listGuid2 = GetListGuid(__Context, ToListId);
		if (__Context.Web.Lists[listGuid].HasExternalDataSource || __Context.Web.Lists[listGuid2].HasExternalDataSource)
		{
			throw new NotSupportedException();
		}
		hostInterface.CopyListItem(Guid.Empty, listGuid, ListItem.Id, listGuid2, Overwrite);
	}

	/// <summary>Finds the field value of an external list that matches an associated field, list, and list item, by using the list identifier (ID) or list name of the associated list.</summary>
	/// <returns>An integer that represents the item ID from the external list.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listIdOrName">A string that represents the GUID of the Windows SharePoint Services 3.0 list ID or the list display name.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldNameInAssociated">A string that represents the field name in the associated list.</param>
	/// <param name="externalListId">A string that represents the GUID that corresponds to the external list or the external list display name.</param>
	/// <param name="fieldNameInExternal">A string that represents the field name in the external list.</param>
	public static int Find(WorkflowContext context, string listIdOrName, int listItem, string fieldNameInAssociated, string externalListId, string fieldNameInExternal)
	{
		return FindWithKey(context, GetListGuid(context, listIdOrName), new SPItemKey(listItem), fieldNameInAssociated, GetListGuid(context, externalListId), fieldNameInExternal).Id;
	}

	public static SPItemKey FindWithKey(WorkflowContext context, string listIdOrName, SPItemKey listItemSPItemKey, string fieldNameInAssociated, string externalListId, string fieldNameInExternal)
	{
		return FindWithKey(context, GetListGuid(context, listIdOrName), listItemSPItemKey, fieldNameInAssociated, GetListGuid(context, externalListId), fieldNameInExternal);
	}

	/// <summary>Finds the field value of an external list that matches an associated field, list, and list item by using the GUID of the associated list identifier (ID).</summary>
	/// <returns>An integer that represents the item ID from the external list.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list ID. May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldNameInAssociated">A string that represents the field name in the associated list.</param>
	/// <param name="externalListId">A string that represents the GUID that corresponds to the external list ID or the external list display name.</param>
	/// <param name="fieldNameInExternal">A string that represents the field name in the external list</param>
	public static int Find(WorkflowContext context, Guid listId, int listItem, string fieldNameInAssociated, Guid externalListId, string fieldNameInExternal)
	{
		return FindWithKey(context, listId, new SPItemKey(listItem), fieldNameInAssociated, externalListId, fieldNameInExternal).Id;
	}

	public static SPItemKey FindWithKey(WorkflowContext context, Guid listId, SPItemKey listItemSPItemKey, string fieldNameInAssociated, Guid externalListId, string fieldNameInExternal)
	{
		SPFieldType type;
		object obj = GetFieldValue(context, listId, listItemSPItemKey, fieldNameInAssociated, out type);
		if ((type == SPFieldType.User || type == SPFieldType.Lookup) && obj is string)
		{
			string text = (string)obj;
			int num = text.IndexOf('#');
			obj = text.Substring(num + 1);
			if (type == SPFieldType.Lookup)
			{
				type = SPFieldType.Text;
			}
		}
		else if (type == SPFieldType.Calculated)
		{
			SPField field = GetField(context, listId, fieldNameInAssociated);
			type = ((SPFieldCalculated)field).OutputType;
			obj = HandleCalculatedValue(context, obj);
		}
		return FindValueWithKey(context, externalListId, fieldNameInExternal, obj, type);
	}

	private static int FindValue(WorkflowContext context, Guid externalListId, string fieldNameInExternal, object fvalue, SPFieldType ftype)
	{
		return FindValueWithKey(context, externalListId, fieldNameInExternal, fvalue, ftype).Id;
	}

	internal static SPItemKey FindValueWithKey(WorkflowContext context, Guid externalListId, string fieldNameInExternal, object fvalue, SPFieldType ftype)
	{
		SPList list = null;
		try
		{
			list = context.Web.Lists[externalListId];
		}
		catch
		{
		}
		return FindValueWithKey(context, list, fieldNameInExternal, fvalue, ftype);
	}

	internal static SPItemKey FindValueWithKey(WorkflowContext context, SPList list, string fieldNameInExternal, object fvalue, SPFieldType ftype)
	{
		SPItemKey sPItemKey = SPItemKey.Empty;
		if (null == list)
		{
			return sPItemKey;
		}
		if (list.HasExternalDataSource)
		{
			try
			{
				sPItemKey = context.GetMatchFromCache(list, fieldNameInExternal, fvalue);
				if (string.IsNullOrEmpty(sPItemKey.Key))
				{
					sPItemKey = FindValueInExternalDataList(context, list, fieldNameInExternal, fvalue);
				}
			}
			catch
			{
			}
		}
		else
		{
			SPQuery query = GenerateFindValueQuery(context, fieldNameInExternal, fvalue, ftype);
			int num = 0;
			SPListItemCollection sPListItemCollection = null;
			try
			{
				sPListItemCollection = list.GetItems(query);
				num = sPListItemCollection.Count;
			}
			catch
			{
				num = 0;
			}
			sPItemKey = context.GetMatchFromCache(list, fieldNameInExternal, fvalue);
			if (0 == num)
			{
				return sPItemKey;
			}
			for (int i = 0; i < num && (sPItemKey.Id <= 0 || sPItemKey.Id > sPListItemCollection[i].ID); i++)
			{
				if (!context.CacheNoLongerMatches(list, sPListItemCollection[i].ID, fieldNameInExternal, fvalue))
				{
					sPItemKey = new SPItemKey(sPListItemCollection[i].ID);
					break;
				}
			}
		}
		return sPItemKey;
	}

	private static SPItemKey FindValueInExternalDataList(WorkflowContext context, SPList list, string fieldNameInExternal, object fvalue)
	{
		SPItemKey empty = SPItemKey.Empty;
		if (list == null || !list.HasExternalDataSource)
		{
			return empty;
		}
		Identity identity = null;
		SPListDataSource dataSource = list.DataSource;
		using (new SPServiceContextNoHttpScope(SPServiceContext.GetContext(list.ParentWeb.Site)))
		{
			if (!BdcClientUtil.CheckSupportedAuthConfiguration(dataSource.LobSystemInstance))
			{
				ULS.SendTraceTag(1731604587u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "The security configuration of the LobSystemInstance does not permit running a workflow activity. Use Secure Store credentials for this LobSystemInstance to enable this scenario.");
				throw new NotSupportedException();
			}
			identity = dataSource.FindMatchingEntity(fieldNameInExternal, fvalue, Compare);
		}
		if (null != identity)
		{
			empty.Key = EntityInstanceIdEncoder.EncodeEntityInstanceId(identity.GetIdentifierValues());
		}
		return empty;
	}

	/// <summary>Finds an item in a list that contains a field value that matches the specified value.</summary>
	/// <returns>The external list item where the matching value is found.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContex" />t object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="externalListId">The GUID of the external list identifier (ID).</param>
	/// <param name="fieldNameInExternal">A string that represents the field name in the external list.</param>
	/// <param name="value">An object that contains the field value to look for in the external list.</param>
	public static int FindValue(WorkflowContext context, Guid externalListId, string fieldNameInExternal, object value)
	{
		return FindValueWithKey(context, externalListId, fieldNameInExternal, value).Id;
	}

	public static SPItemKey FindValueWithKey(WorkflowContext context, Guid externalListId, string fieldNameInExternal, object value)
	{
		SPList sPList = null;
		try
		{
			sPList = context.Web.Lists[externalListId];
		}
		catch
		{
			return SPItemKey.Empty;
		}
		return FindValueWithKey(context, sPList, fieldNameInExternal, value);
	}

	private static SPItemKey FindValueWithKey(WorkflowContext context, SPList externalList, string fieldNameInExternal, object value)
	{
		SPFieldType sPFieldType = SPFieldType.Invalid;
		if (!externalList.HasExternalDataSource)
		{
			SPField field = GetField(externalList, fieldNameInExternal);
			if (null == field)
			{
				return SPItemKey.Empty;
			}
			sPFieldType = field.Type;
			switch (sPFieldType)
			{
			case SPFieldType.Invalid:
				return SPItemKey.Empty;
			case SPFieldType.Calculated:
				sPFieldType = ((SPFieldCalculated)field).OutputType;
				break;
			}
			if (sPFieldType == SPFieldType.Counter && fieldNameInExternal == "ID" && value is int)
			{
				return new SPItemKey((int)value);
			}
		}
		return FindValueWithKey(context, externalList, fieldNameInExternal, value, sPFieldType);
	}

	/// <summary>Finds an item in a list that contains a field value that matches the specified value.</summary>
	/// <returns>The external list item where the matching value is found.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="externalListId">A string that represents the GUID that corresponds to the external list or the external list display name.</param>
	/// <param name="fieldNameInExternal">A string that represents the field name in the external list.</param>
	/// <param name="value">An object that contains the field value to find in the external list.</param>
	public static int FindValue(WorkflowContext context, string externalListId, string fieldNameInExternal, object value)
	{
		return FindValueWithKey(context, GetListGuid(context, externalListId), fieldNameInExternal, value).Id;
	}

	public static SPItemKey FindValueWithKey(WorkflowContext context, string externalListId, string fieldNameInExternal, object value)
	{
		return FindValueWithKey(context, GetListGuid(context, externalListId), fieldNameInExternal, value);
	}

	public static bool HTLookupBool(WorkflowContext context, Hashtable collection, string fieldName)
	{
		object fvalue = collection[fieldName];
		return HandleBoolReturn(context, fvalue, SPFieldType.Boolean);
	}

	public static DateTime HTLookupDateTime(WorkflowContext context, Hashtable collection, string fieldName)
	{
		object fvalue = collection[fieldName];
		return HandleDateTimeReturn(context, fvalue, SPFieldType.DateTime, setKindLocal: true);
	}

	public static double HTLookupDouble(WorkflowContext context, Hashtable collection, string fieldName)
	{
		object fvalue = collection[fieldName];
		return HandleDoubleReturn(context, fvalue, SPFieldType.Number);
	}

	public static string HTLookupFriendlyString(WorkflowContext context, Hashtable collection, string fieldName)
	{
		object fvalue = collection[fieldName];
		return HandleFriendlyStringReturn(context, fvalue, SPFieldType.Text, Guid.Empty, string.Empty);
	}

	public static int HTLookupInt(WorkflowContext context, Hashtable collection, string fieldName)
	{
		object fvalue = collection[fieldName];
		return HandleIntReturn(context, fvalue, SPFieldType.Integer);
	}

	public static string HTLookupString(WorkflowContext context, Hashtable collection, string fieldName)
	{
		object fvalue = collection[fieldName];
		return HandleStringReturn(context, fvalue, SPFieldType.Text);
	}

	public static string HTLookupUser(WorkflowContext context, Hashtable collection, string fieldName)
	{
		object fvalue = collection[fieldName];
		return HandleUserReturn(context, fvalue, SPFieldType.User);
	}

	public static bool CheckPermission(WorkflowContext context, string currentListId, int currentListItem, ArrayList users, ArrayList roles, string targetListId, int targetListItem)
	{
		return CheckPermission(context, currentListId, new SPItemKey(currentListItem), users, roles, targetListId, new SPItemKey(targetListItem));
	}

	public static bool CheckPermission(WorkflowContext context, string currentListId, SPItemKey currentListItem, ArrayList users, ArrayList roles, string targetListId, SPItemKey targetListItem)
	{
		return CheckPermission(context, GetListGuid(context, currentListId), currentListItem, users, roles, GetListGuid(context, targetListId), targetListItem, usePermissionLevel: false);
	}

	public static bool CheckPermissionExact(WorkflowContext context, string currentListId, int currentListItem, ArrayList users, ArrayList roles, string targetListId, int targetListItem)
	{
		return CheckPermissionExact(context, currentListId, new SPItemKey(currentListItem), users, roles, targetListId, new SPItemKey(targetListItem));
	}

	public static bool CheckPermissionExact(WorkflowContext context, string currentListId, SPItemKey currentListItem, ArrayList users, ArrayList roles, string targetListId, SPItemKey targetListItem)
	{
		return CheckPermission(context, GetListGuid(context, currentListId), currentListItem, users, roles, GetListGuid(context, targetListId), targetListItem, usePermissionLevel: true);
	}

	public static bool CheckPermission(WorkflowContext context, Guid currentListId, int currentListItem, ArrayList users, ArrayList roles, Guid targetListId, int targetListItem, bool usePermissionLevel)
	{
		return CheckPermission(context, currentListId, new SPItemKey(currentListItem), users, roles, targetListId, new SPItemKey(targetListItem), usePermissionLevel);
	}

	public static bool CheckPermission(WorkflowContext context, Guid currentListId, SPItemKey currentListItem, ArrayList users, ArrayList roles, Guid targetListId, SPItemKey targetListItem, bool usePermissionLevel)
	{
		if (context == null || users == null || roles == null || users.Count == 0 || roles.Count == 0 || targetListId == Guid.Empty)
		{
			throw new ArgumentException();
		}
		try
		{
			SPList sPList = context.Web.Lists[targetListId];
			if (sPList.HasExternalDataSource)
			{
				throw new NotSupportedException();
			}
			if (targetListItem.Id == -1)
			{
				throw new ArgumentException();
			}
			SPBasePermissions requestedBasePerms = SPBasePermissions.EmptyMask;
			List<int> list = null;
			List<string> list2 = null;
			if (!usePermissionLevel)
			{
				list = new List<int>();
				list2 = new List<string>();
			}
			HybridDictionary cachedPermissions = context.GetCachedPermissions(sPList, targetListItem);
			PermissionsHelper permissionsHelper = new PermissionsHelper(context);
			ArrayList arrayList = permissionsHelper.ConvertUsers(users, list2, list);
			ArrayList roles2 = permissionsHelper.ConvertRoles(roles, ref requestedBasePerms);
			if (usePermissionLevel)
			{
				foreach (object item in arrayList)
				{
					if (!(cachedPermissions[item] is ArrayList { Count: not 0 } arrayList2))
					{
						return false;
					}
					if (!permissionsHelper.Contains(arrayList2, roles2, usePermissionLevel: true))
					{
						return false;
					}
				}
			}
			else
			{
				foreach (int item2 in list)
				{
					if (!(cachedPermissions[item2] is ArrayList { Count: not 0 } arrayList3))
					{
						return false;
					}
					if (!permissionsHelper.Contains(arrayList3, roles2, usePermissionLevel: false))
					{
						return false;
					}
				}
				SPListItem listItem = context.GetListItem(sPList, targetListItem);
				foreach (string item3 in list2)
				{
					SPBasePermissions sPBasePermissions = listItem.GetUserEffectivePermissions(item3);
					if (!context.Web.IsRootWeb)
					{
						requestedBasePerms = (SPBasePermissions)((ulong)requestedBasePerms & 0xFFFFFFFFFFBFFFFFuL);
						sPBasePermissions = (SPBasePermissions)((ulong)sPBasePermissions & 0xFFFFFFFFFFBFFFFFuL);
					}
					if ((sPBasePermissions | requestedBasePerms) != sPBasePermissions)
					{
						return false;
					}
				}
			}
		}
		catch (Exception ex)
		{
			string errorString = SR.GetString(CurrentUICulture(context), "WorkflowCheckListItemSpecialPermissionsError");
			string text = string.Empty;
			if (ex is UnauthorizedAccessException)
			{
				text = SR.GetString(CurrentUICulture(context), "CheckPermissionAccessDeniedLogMessage");
				ULS.SendTraceTag(946696312u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, text);
			}
			else if (ex is NotSupportedException)
			{
				text = SPResource.GetString(CurrentUICulture(context), "WorkflowExternalListItemPermissionError");
			}
			LogError(context, text, errorString);
			if (ex is InvalidCastException)
			{
				throw new ArgumentException();
			}
			throw;
		}
		return true;
	}

	private static object WILookup(WorkflowContext context, string fieldName, out SPFieldType fType)
	{
		return WILookup(context, "", 0, fieldName, out fType);
	}

	private static object WILookup(WorkflowContext context, string ignorestr, int ignoreint, string fieldName, out SPFieldType fType)
	{
		object result;
		switch (fieldName)
		{
		case "AssociatorUser":
			result = context.AssociatorUser;
			fType = SPFieldType.User;
			break;
		case "InitiatorUser":
			result = context.InitiatorUser;
			fType = SPFieldType.User;
			break;
		case "CurrentUser":
			result = context.CurrentUser;
			fType = SPFieldType.User;
			break;
		case "StartedDateTime":
			result = context.StartedDateTime;
			fType = SPFieldType.DateTime;
			break;
		case "LastRunDateTime":
			result = context.LastRunDateTime;
			fType = SPFieldType.DateTime;
			break;
		case "AssociationTitle":
			result = context.AssociationTitle;
			fType = SPFieldType.Text;
			break;
		case "WorkflowInstanceId":
			result = context.WorkflowInstanceId;
			fType = SPFieldType.Guid;
			break;
		case "WorkflowStatusUrl":
			result = context.WorkflowStatusUrl;
			fType = SPFieldType.Text;
			break;
		case "ItemName":
			result = context.ItemName;
			fType = SPFieldType.Text;
			break;
		case "AllowManual":
			result = context.AllowManual;
			fType = SPFieldType.Boolean;
			break;
		case "PermissionsManual":
			result = context.PermissionsManual;
			fType = SPFieldType.Boolean;
			break;
		case "AutoStartCreate":
			result = context.AutoStartCreate;
			fType = SPFieldType.Boolean;
			break;
		case "AutoStartChange":
			result = context.AutoStartChange;
			fType = SPFieldType.Boolean;
			break;
		case "AllowDefaultContentApproval":
			result = context.AllowDefaultContentApproval;
			fType = SPFieldType.Boolean;
			break;
		case "CurrentWebUrl":
			result = context.CurrentWebUrl;
			fType = SPFieldType.Text;
			break;
		case "CurrentItemUrl":
			result = context.CurrentItemUrl;
			fType = SPFieldType.Text;
			break;
		default:
			result = null;
			fType = SPFieldType.Invalid;
			break;
		}
		return result;
	}

	public static string WILookupUser(WorkflowContext context, string fieldName)
	{
		return WILookupUser(context, "", SPItemKey.Empty, fieldName);
	}

	public static string WILookupUser(WorkflowContext context, string ignorestr, int ignoreint, string fieldName)
	{
		SPFieldType fType;
		object fvalue = WILookup(context, fieldName, out fType);
		return HandleUserReturn(context, fvalue, fType);
	}

	public static string WILookupUser(WorkflowContext context, string ignorestr, SPItemKey ignoreitemkey, string fieldName)
	{
		SPFieldType fType;
		object fvalue = WILookup(context, fieldName, out fType);
		return HandleUserReturn(context, fvalue, fType);
	}

	public static DateTime WILookupDateTime(WorkflowContext context, string fieldName)
	{
		return WILookupDateTime(context, "", SPItemKey.Empty, fieldName);
	}

	public static DateTime WILookupDateTime(WorkflowContext context, string ignorestr, int ignoreint, string fieldName)
	{
		SPFieldType fType;
		object fvalue = WILookup(context, fieldName, out fType);
		return HandleDateTimeReturn(context, fvalue, fType, setKindLocal: false);
	}

	public static DateTime WILookupDateTime(WorkflowContext context, string ignorestr, SPItemKey ignoreitemkey, string fieldName)
	{
		SPFieldType fType;
		object fvalue = WILookup(context, fieldName, out fType);
		return HandleDateTimeReturn(context, fvalue, fType, setKindLocal: false);
	}

	public static string WILookupString(WorkflowContext context, string fieldName)
	{
		return WILookupString(context, "", SPItemKey.Empty, fieldName);
	}

	public static string WILookupString(WorkflowContext context, string ignorestr, int ignoreint, string fieldName)
	{
		SPFieldType fType;
		object fvalue = WILookup(context, fieldName, out fType);
		return HandleStringReturn(context, fvalue, fType);
	}

	public static string WILookupString(WorkflowContext context, string ignorestr, SPItemKey ignoreitemkey, string fieldName)
	{
		SPFieldType fType;
		object fvalue = WILookup(context, fieldName, out fType);
		return HandleStringReturn(context, fvalue, fType);
	}

	public static string WILookupFriendlyString(WorkflowContext context, string fieldName)
	{
		return WILookupFriendlyString(context, "", SPItemKey.Empty, fieldName);
	}

	public static string WILookupFriendlyString(WorkflowContext context, string ignorestr, int ignoreint, string fieldName)
	{
		SPFieldType fType;
		object fvalue = WILookup(context, fieldName, out fType);
		return HandleFriendlyStringReturn(context, fvalue, fType, Guid.Empty, fieldName);
	}

	public static string WILookupFriendlyString(WorkflowContext context, string ignorestr, SPItemKey ignoreitemkey, string fieldName)
	{
		SPFieldType fType;
		object fvalue = WILookup(context, fieldName, out fType);
		return HandleFriendlyStringReturn(context, fvalue, fType, Guid.Empty, fieldName);
	}

	public static bool WILookupBool(WorkflowContext context, string fieldName)
	{
		return WILookupBool(context, "", SPItemKey.Empty, fieldName);
	}

	public static bool WILookupBool(WorkflowContext context, string ignorestr, int ignoreint, string fieldName)
	{
		SPFieldType fType;
		object fvalue = WILookup(context, fieldName, out fType);
		return HandleBoolReturn(context, fvalue, fType);
	}

	public static bool WILookupBool(WorkflowContext context, string ignorestr, SPItemKey ignoreitemkey, string fieldName)
	{
		SPFieldType fType;
		object fvalue = WILookup(context, fieldName, out fType);
		return HandleBoolReturn(context, fvalue, fType);
	}

	/// <summary>Retrieves a user logon name from a field for a specified Windows SharePoint Services 3.0 list item when the list GUID or list name is known.</summary>
	/// <returns>A user logon name from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listIdOrName">A string that represents either the GUID of the Windows SharePoint Services 3.0 list or the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a string value.</param>
	public static string LookupUser(WorkflowContext context, string listIdOrName, int listItem, string fieldName)
	{
		return LookupUser(context, listIdOrName, new SPItemKey(listItem), fieldName);
	}

	public static string LookupUser(WorkflowContext context, string listIdOrName, SPItemKey listItem, string fieldName)
	{
		return LookupUser(context, GetListGuid(context, listIdOrName), listItem, fieldName);
	}

	private static object LookupByFieldType(WorkflowContext context, Guid listId, int listItem, string fieldName)
	{
		return LookupByFieldType(context, listId, new SPItemKey(listItem), fieldName);
	}

	private static object LookupByFieldType(WorkflowContext context, Guid listId, SPItemKey listItem, string fieldName)
	{
		SPFieldType type = GetFieldType(context, listId, fieldName);
		return type switch
		{
			SPFieldType.User => LookupUser(context, listId, listItem, fieldName), 
			SPFieldType.DateTime => LookupDateTime(context, listId, listItem, fieldName), 
			_ => GetFieldValue(context, listId, listItem, fieldName, out type), 
		};
	}

	/// <summary>Retrieves a user logon name from a field for a specified Windows SharePoint Services 3.0 list item when the list GUID is known.</summary>
	/// <returns>A user logon name from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">The GUID of the Windows SharePoint Services 3.0 list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a user logon name.</param>
	public static string LookupUser(WorkflowContext context, Guid listId, int listItem, string fieldName)
	{
		return LookupUser(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static string LookupUser(WorkflowContext context, Guid listId, SPItemKey listItem, string fieldName)
	{
		SPFieldType type;
		object fieldValue = GetFieldValue(context, listId, listItem, fieldName, out type);
		return HandleUserReturn(context, fieldValue, type);
	}

	private static string HandleUserReturn(WorkflowContext context, object fvalue, SPFieldType fType)
	{
		if (fType == SPFieldType.User && null != fvalue)
		{
			return ResolveUserField(context, fvalue);
		}
		return null;
	}

	/// <summary>Retrieves a user logon value for a specified Windows SharePoint Services 3.0 list item from a specified field.</summary>
	/// <returns>The value of a specified SPFieldType.User field.</returns>
	/// <param name="context"></param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a Boolean value.</param>
	public static string CustomLookupUser(WorkflowContext context, string listId, int listItem, string fieldName)
	{
		return CustomLookupUser(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static string CustomLookupUser(WorkflowContext context, string listId, SPItemKey listItem, string fieldName)
	{
		return LookupUser(context, listId, listItem, fieldName);
	}

	/// <summary>Retrieves the DateTime value of a field for a specified Windows SharePoint Services 3.0 list item when the list item GUID is known.</summary>
	/// <returns>A DateTime value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listIdOrName">A string that represents the GUID of the Windows SharePoint Services 3.0 list ID or display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a Boolean value.</param>
	public static DateTime LookupDateTime(WorkflowContext context, string listIdOrName, int listItem, string fieldName)
	{
		return LookupDateTime(context, listIdOrName, new SPItemKey(listItem), fieldName);
	}

	public static DateTime LookupDateTime(WorkflowContext context, string listIdOrName, SPItemKey listItem, string fieldName)
	{
		return LookupDateTime(context, GetListGuid(context, listIdOrName), listItem, fieldName);
	}

	/// <summary>Retrieves the DateTime value of a field for a specified Windows SharePoint Services 3.0 list item when the list item GUID is known.</summary>
	/// <returns>A DateTime value from the specified field.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">The GUID of the Windows SharePoint Services 3.0 list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a Boolean value.</param>
	public static DateTime LookupDateTime(WorkflowContext context, Guid listId, int listItem, string fieldName)
	{
		return LookupDateTime(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static DateTime LookupDateTime(WorkflowContext context, Guid listId, SPItemKey listItem, string fieldName)
	{
		SPFieldType type;
		object fieldValue = GetFieldValue(context, listId, listItem, fieldName, out type);
		return HandleDateTimeReturn(context, fieldValue, type, setKindLocal: true);
	}

	private static DateTime HandleDateTimeReturn(WorkflowContext context, object fvalue, SPFieldType fType, bool setKindLocal)
	{
		DateTime result = DateTime.MinValue;
		if (fType == SPFieldType.DateTime && null != fvalue)
		{
			if (fvalue is DateTime)
			{
				result = (DateTime)fvalue;
				if (setKindLocal)
				{
					result = DateTime.SpecifyKind(result, DateTimeKind.Local);
				}
			}
			else if (DateTime.TryParse(fvalue.ToString(), CurrentCulture(context), DateTimeStyles.RoundtripKind, out result))
			{
				if (setKindLocal)
				{
					result = DateTime.SpecifyKind(result, DateTimeKind.Local);
				}
			}
			else
			{
				result = DateTime.MinValue;
			}
		}
		else if (fType == SPFieldType.Calculated && fvalue is string)
		{
			object obj = HandleCalculatedValue(context, fvalue);
			if (obj is DateTime)
			{
				result = (DateTime)obj;
			}
		}
		return result;
	}

	/// <summary>Retrieves the DateTime value of a field for a specified Windows SharePoint Services 3.0 list and list item.</summary>
	/// <returns>A DateTime value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a Boolean value.</param>
	public static DateTime CustomLookupDateTime(WorkflowContext context, string listId, int listItem, string fieldName)
	{
		return CustomLookupDateTime(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static DateTime CustomLookupDateTime(WorkflowContext context, string listId, SPItemKey listItem, string fieldName)
	{
		return LookupDateTime(context, listId, listItem, fieldName);
	}

	/// <summary>Retrieves a string value from a field for a specified Windows SharePoint Services 3.0 list item when the list GUID or list name is known.</summary>
	/// <returns>A string value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listIdOrName">A string that represents either the GUID of the Windows SharePoint Services 3.0 list or the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a string value.</param>
	public static string LookupString(WorkflowContext context, string listIdOrName, int listItem, string fieldName)
	{
		return LookupString(context, listIdOrName, new SPItemKey(listItem), fieldName);
	}

	public static string LookupString(WorkflowContext context, string listIdOrName, SPItemKey listItem, string fieldName)
	{
		return LookupString(context, GetListGuid(context, listIdOrName), listItem, fieldName);
	}

	/// <summary>Retrieves a string value from a field for a specified Windows SharePoint Services 3.0 list item when the list GUID is known.</summary>
	/// <returns>A string value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">The GUID of the Windows SharePoint Services 3.0 list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a string value.</param>
	public static string LookupString(WorkflowContext context, Guid listId, int listItem, string fieldName)
	{
		return LookupString(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static string LookupString(WorkflowContext context, Guid listId, SPItemKey listItem, string fieldName)
	{
		SPFieldType type;
		object fieldValue = GetFieldValue(context, listId, listItem, fieldName, out type);
		return HandleStringReturn(context, fieldValue, type);
	}

	private static string HandleStringReturn(WorkflowContext context, object fvalue, SPFieldType fType)
	{
		if (null == fvalue)
		{
			return null;
		}
		if (fType == SPFieldType.Calculated && fvalue is string)
		{
			object obj = HandleCalculatedValue(context, fvalue);
			if (obj is string)
			{
				return obj as string;
			}
			return fvalue as string;
		}
		if (fvalue is string)
		{
			return fvalue as string;
		}
		return fvalue.ToString();
	}

	/// <summary>Retrieves a string value from a field for a specified Windows SharePoint Services 3.0 list and list item.</summary>
	/// <returns>An integer value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a Boolean value.</param>
	public static string CustomLookupString(WorkflowContext context, string listId, int listItem, string fieldName)
	{
		return CustomLookupString(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static string CustomLookupString(WorkflowContext context, string listId, SPItemKey listItem, string fieldName)
	{
		return LookupString(context, listId, listItem, fieldName);
	}

	/// <summary>Retrieves a string value from a field for a specified Windows SharePoint Services 3.0 list item when the list GUID is known.</summary>
	/// <returns>A string value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listIdOrName">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID) or the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a string value.</param>
	public static string LookupFriendlyString(WorkflowContext context, string listIdOrName, int listItem, string fieldName)
	{
		return LookupFriendlyString(context, listIdOrName, new SPItemKey(listItem), fieldName);
	}

	public static string LookupFriendlyString(WorkflowContext context, string listIdOrName, SPItemKey listItem, string fieldName)
	{
		return LookupFriendlyString(context, GetListGuid(context, listIdOrName), listItem, fieldName);
	}

	/// <summary>Retrieves a string value from a field for a specified Windows SharePoint Services 3.0 list item when the list GUID is known.</summary>
	/// <returns>A string value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">The GUID of the Windows SharePoint Services 3.0 list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a string value.</param>
	public static string LookupFriendlyString(WorkflowContext context, Guid listId, int listItem, string fieldName)
	{
		return LookupFriendlyString(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static string LookupFriendlyString(WorkflowContext context, Guid listId, SPItemKey listItem, string fieldName)
	{
		SPFieldType type;
		object fieldValue = GetFieldValue(context, listId, listItem, fieldName, out type);
		return HandleFriendlyStringReturn(context, fieldValue, type, listId, fieldName);
	}

	private static string HandleFriendlyStringReturn(WorkflowContext context, object fvalue, SPFieldType fType, Guid listId, string fieldName)
	{
		if (null == fvalue)
		{
			return null;
		}
		string text = fvalue as string;
		switch (fType)
		{
		case SPFieldType.URL:
			if (null != text)
			{
				int num = text.IndexOf(',');
				fvalue = text.Substring(0, num);
			}
			break;
		case SPFieldType.User:
			fvalue = ResolveUserField(context, fvalue);
			break;
		case SPFieldType.Lookup:
			if (null != text)
			{
				int num = text.IndexOf(";#");
				if (num >= 0)
				{
					fvalue = text.Substring(num + 2);
				}
			}
			else
			{
				if (!(fvalue is IList))
				{
					break;
				}
				IList list = (IList)fvalue;
				StringBuilder stringBuilder = new StringBuilder();
				foreach (object item in list)
				{
					if (stringBuilder.Length > 0)
					{
						stringBuilder.Append("; ");
					}
					text = item.ToString();
					int num = text.IndexOf(";#");
					if (num >= 0)
					{
						stringBuilder.Append(text.Substring(num + 2));
					}
					else
					{
						stringBuilder.Append(text);
					}
				}
				fvalue = stringBuilder.ToString();
			}
			break;
		case SPFieldType.MultiChoice:
			if (null != text)
			{
				if (text.StartsWith(";#"))
				{
					text = text.Substring(2);
				}
				if (text.EndsWith(";#"))
				{
					text = text.Substring(0, text.Length - 2);
				}
				fvalue = text.Replace(";#", "; ");
			}
			break;
		case SPFieldType.DateTime:
		{
			DateTime dateTime = (DateTime)fvalue;
			bool flag = 1 == 0;
			SPWeb web = context.Web;
			fvalue = dateTime.ToString(web.Locale.DateTimeFormat);
			break;
		}
		case SPFieldType.Calculated:
		{
			SPFieldCalculated sPFieldCalculated = (SPFieldCalculated)GetField(context, listId, fieldName);
			object obj = HandleCalculatedValue(context, fvalue);
			if (obj != null)
			{
				SPWeb web = context.Web;
				if (sPFieldCalculated.OutputType == SPFieldType.Boolean)
				{
					return ((bool)obj).ToString(web.Locale);
				}
				if (sPFieldCalculated.OutputType == SPFieldType.DateTime)
				{
					return ((DateTime)obj).ToString(web.Locale.DateTimeFormat);
				}
				if (sPFieldCalculated.OutputType == SPFieldType.Number || sPFieldCalculated.OutputType == SPFieldType.Currency)
				{
					return ((double)obj).ToString(web.Locale);
				}
				return obj.ToString();
			}
			return string.Empty;
		}
		}
		return (null == fvalue) ? null : ((!(fvalue is string)) ? fvalue.ToString() : (fvalue as string));
	}

	private static bool LooksLikeInternal(SPFieldType fType, string fieldAsString)
	{
		if (null == fieldAsString)
		{
			return false;
		}
		switch (fType)
		{
		case SPFieldType.URL:
		{
			int num = fieldAsString.IndexOf(',');
			return num > 0;
		}
		case SPFieldType.Lookup:
			try
			{
				int num = fieldAsString.IndexOf(";#");
				if (num < 0)
				{
					return false;
				}
				string s = fieldAsString.Substring(0, num);
				int num2 = int.Parse(s);
				return num2 > 0;
			}
			catch (Exception)
			{
				return false;
			}
		case SPFieldType.MultiChoice:
			return fieldAsString.StartsWith(";#") && fieldAsString.EndsWith(";#");
		case SPFieldType.User:
			return false;
		default:
			return true;
		}
	}

	/// <summary>Retrieves a string value from a field for a specified Windows SharePoint Services 3.0 list and list item.</summary>
	/// <returns>A string value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that representing the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a Boolean value.</param>
	public static string CustomLookupFriendlyString(WorkflowContext context, string listId, int listItem, string fieldName)
	{
		return CustomLookupFriendlyString(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static string CustomLookupFriendlyString(WorkflowContext context, string listId, SPItemKey listItem, string fieldName)
	{
		return LookupFriendlyString(context, listId, listItem, fieldName);
	}

	/// <summary>Retrieves the Boolean value of a field for a specified Windows SharePoint Services 3.0 list item when the list item GUID or list name is known.</summary>
	/// <returns>true or false value from the specified field.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listIdOrName">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID) or the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a Boolean value.</param>
	public static bool LookupBool(WorkflowContext context, string listIdOrName, int listItem, string fieldName)
	{
		return LookupBool(context, listIdOrName, new SPItemKey(listItem), fieldName);
	}

	public static bool LookupBool(WorkflowContext context, string listIdOrName, SPItemKey listItem, string fieldName)
	{
		return LookupBool(context, GetListGuid(context, listIdOrName), listItem, fieldName);
	}

	/// <summary>Retrieves the Boolean value of a field for a specified Windows SharePoint Services 3.0 list item when the list item GUID is known.</summary>
	/// <returns>true or false value from the specified field.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">The GUID of the Windows SharePoint Services 3.0 list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a Boolean value.</param>
	public static bool LookupBool(WorkflowContext context, Guid listId, int listItem, string fieldName)
	{
		return LookupBool(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static bool LookupBool(WorkflowContext context, Guid listId, SPItemKey listItem, string fieldName)
	{
		SPFieldType type;
		object fieldValue = GetFieldValue(context, listId, listItem, fieldName, out type);
		return HandleBoolReturn(context, fieldValue, type);
	}

	internal static bool HandleBoolReturn(WorkflowContext context, object fvalue, SPFieldType fType)
	{
		bool result = false;
		if (null == fvalue)
		{
			result = false;
		}
		else if (fvalue is bool)
		{
			result = (bool)fvalue;
		}
		else if (fType == SPFieldType.Calculated && fvalue is string)
		{
			object obj = HandleCalculatedValue(context, fvalue);
			if (obj is bool)
			{
				result = (bool)obj;
			}
		}
		else
		{
			try
			{
				result = (fvalue as IConvertible).ToBoolean(CultureInfo.InvariantCulture);
			}
			catch (Exception)
			{
				result = false;
			}
		}
		return result;
	}

	/// <summary>Retrieves the Boolean value of a field for a specified Windows SharePoint Services 3.0 list and list item.</summary>
	/// <returns>True or false value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a Boolean value.</param>
	public static bool CustomLookupBool(WorkflowContext context, string listId, int listItem, string fieldName)
	{
		return CustomLookupBool(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static bool CustomLookupBool(WorkflowContext context, string listId, SPItemKey listItem, string fieldName)
	{
		return LookupBool(context, listId, listItem, fieldName);
	}

	/// <summary>Retrieves an integer value from a field for a specified Windows SharePoint Services 3.0 list item when the list GUID or list name is known.</summary>
	/// <returns>An integer value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listIdOrName">A string that represents either the GUID of the Windows SharePoint Services 3.0 list or the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve an integer value.</param>
	public static int LookupInt(WorkflowContext context, string listIdOrName, int listItem, string fieldName)
	{
		return LookupInt(context, listIdOrName, new SPItemKey(listItem), fieldName);
	}

	public static int LookupInt(WorkflowContext context, string listIdOrName, SPItemKey listItem, string fieldName)
	{
		return LookupInt(context, GetListGuid(context, listIdOrName), listItem, fieldName);
	}

	/// <summary>Retrieves an integer value from a field for a specified Windows SharePoint Services 3.0 list item when the list GUID is known.</summary>
	/// <returns>An integer value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">The GUID of the Windows SharePoint Services 3.0 list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a Boolean value.</param>
	public static int LookupInt(WorkflowContext context, Guid listId, int listItem, string fieldName)
	{
		return LookupInt(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static int LookupInt(WorkflowContext context, Guid listId, SPItemKey listItem, string fieldName)
	{
		SPFieldType type;
		object fieldValue = GetFieldValue(context, listId, listItem, fieldName, out type);
		return HandleIntReturn(context, fieldValue, type);
	}

	internal static int HandleIntReturn(WorkflowContext context, object fvalue, SPFieldType fType)
	{
		if (null == fvalue)
		{
			return 0;
		}
		if (!(fvalue is int result))
		{
			if (fType == SPFieldType.Lookup && fvalue is string)
			{
				string text = (string)fvalue;
				int num = text.IndexOf(";#");
				if (num > 0)
				{
					text = text.Substring(0, num);
				}
				return Convert.ToInt32(text, CultureInfo.InvariantCulture);
			}
			try
			{
				return (fvalue as IConvertible).ToInt32(CultureInfo.InvariantCulture);
			}
			catch (Exception)
			{
			}
			return 0;
		}
		return result;
	}

	/// <summary>Retrieves an integer value from a field for a specified Windows SharePoint Services 3.0 list item.</summary>
	/// <returns>An integer value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a Boolean value.</param>
	public static int CustomLookupInt(WorkflowContext context, string listId, int listItem, string fieldName)
	{
		return CustomLookupInt(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static int CustomLookupInt(WorkflowContext context, string listId, SPItemKey listItem, string fieldName)
	{
		return LookupInt(context, listId, listItem, fieldName);
	}

	/// <summary>Retrieves the double value for a specified Windows SharePoint Services 3.0 list item from a specified field when the list GUID or the list name is known.</summary>
	/// <returns>A double value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listIdOrName">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID) or the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a double value.</param>
	public static double LookupDouble(WorkflowContext context, string listIdOrName, int listItem, string fieldName)
	{
		return LookupDouble(context, listIdOrName, new SPItemKey(listItem), fieldName);
	}

	public static double LookupDouble(WorkflowContext context, string listIdOrName, SPItemKey listItem, string fieldName)
	{
		return LookupDouble(context, GetListGuid(context, listIdOrName), listItem, fieldName);
	}

	/// <summary>Retrieves the double value from a field for a specified Windows SharePoint Services 3.0 list item when the list GUID is known.</summary>
	/// <returns>A double value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a double value.</param>
	public static double LookupDouble(WorkflowContext context, Guid listId, int listItem, string fieldName)
	{
		return LookupDouble(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static double LookupDouble(WorkflowContext context, Guid listId, SPItemKey listItem, string fieldName)
	{
		SPFieldType type;
		object fieldValue = GetFieldValue(context, listId, listItem, fieldName, out type);
		return HandleDoubleReturn(context, fieldValue, type);
	}

	internal static double HandleDoubleReturn(WorkflowContext context, object fvalue, SPFieldType fType)
	{
		if (null == fvalue)
		{
			return 0.0;
		}
		if (!(fvalue is double result))
		{
			if (fType == SPFieldType.Calculated && fvalue is string)
			{
				if (HandleCalculatedValue(context, fvalue) is double result2)
				{
					return result2;
				}
			}
			else
			{
				try
				{
					return (fvalue as IConvertible).ToDouble(CultureInfo.InvariantCulture);
				}
				catch (Exception)
				{
				}
			}
			return 0.0;
		}
		return result;
	}

	/// <summary>Retrieves the double value from a field for a specified Windows SharePoint Services 3.0 list and list item.</summary>
	/// <returns>A double value from the specified field.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that represents the name of the field in the list from which you want to retrieve a Boolean value.</param>
	public static double CustomLookupDouble(WorkflowContext context, string listId, int listItem, string fieldName)
	{
		return CustomLookupDouble(context, listId, new SPItemKey(listItem), fieldName);
	}

	public static double CustomLookupDouble(WorkflowContext context, string listId, SPItemKey listItem, string fieldName)
	{
		return LookupDouble(context, listId, listItem, fieldName);
	}

	private static object HandleCalculatedValue(WorkflowContext context, object inData)
	{
		if (inData != null && inData is string)
		{
			string text = (string)inData;
			int num = text.IndexOf(";#");
			if (num > 0)
			{
				string text2 = text.Substring(0, num).ToUpper();
				string text3 = text.Substring(num + 2);
				switch (text2)
				{
				case "STRING":
					return text3;
				case "BOOLEAN":
					if (text3 == "TRUE" || text3 == "-1" || text3 == "1")
					{
						return true;
					}
					return false;
				case "FLOAT":
					return Convert.ToDouble(text3, CultureInfo.InvariantCulture);
				case "DATETIME":
				{
					DateTime value = Convert.ToDateTime(text3, DateTimeFormatInfo.InvariantInfo);
					return DateTime.SpecifyKind(value, DateTimeKind.Local);
				}
				default:
					return inData;
				}
			}
		}
		return inData;
	}

	internal static void SetModerationStatus(IListItemService hostInterface, WorkflowContext __Context, string __ListId, SPItemKey __ListItem, string ModerationStatus, string Comments)
	{
		Hashtable hashtable = new Hashtable();
		SPModerationStatusType sPModerationStatusType = (SPModerationStatusType)Enum.Parse(typeof(SPModerationStatusType), ModerationStatus, ignoreCase: true);
		Guid listGuid = GetListGuid(__Context, __ListId);
		hashtable.Add("_ModerationStatus", (int)sPModerationStatusType);
		if (Comments != null)
		{
			hashtable.Add("_ModerationComments", Comments);
		}
		ActivityHelper.DoCorrectUpdateMethod(__Context, __ListItem, listGuid, hashtable, hostInterface);
		if (null != __Context)
		{
			SPWeb web = __Context.Web;
			SPList list = web.Lists[listGuid];
			__Context.CacheFieldValue(list, __ListItem, "_ModerationStatus", (int)sPModerationStatusType);
			if (Comments != null)
			{
				__Context.CacheFieldValue(list, __ListItem, "_ModerationComments", Comments);
			}
		}
	}

	internal static string SubmitFile(ISharePointService hostInterface, WorkflowContext __Context, string Action, string Destination, string Explanation, string __ListId, SPItemKey __ListItem, Guid WorkflowInstanceId)
	{
		TimeSpan duration = TimeSpan.MaxValue;
		int userId = -1;
		string empty = string.Empty;
		OfficialFileResult officialFileResult = OfficialFileResult.Success;
		string additionalInformation = null;
		string name = Enum.GetName(typeof(OfficialFileResult), OfficialFileResult.UnknownError);
		if (null == __Context)
		{
			throw new ArgumentException();
		}
		SPWeb web = __Context.Web;
		Guid empty2 = Guid.Empty;
		SPItemKey empty3 = SPItemKey.Empty;
		if (string.IsNullOrEmpty(__ListId))
		{
			empty2 = GetListGuid(__Context, __Context.ListId);
			empty3 = new SPItemKey(__Context.ItemId);
		}
		else
		{
			empty2 = GetListGuid(__Context, __ListId);
			empty3 = __ListItem;
		}
		SPList sPList = web.Lists[empty2];
		if (sPList.HasExternalDataSource)
		{
			throw new NotSupportedException();
		}
		if (SPItemKey.IsEmpty(empty3))
		{
			return name;
		}
		SPListItem listItem = __Context.GetListItem(sPList, empty3);
		try
		{
			if (listItem.File != null)
			{
				userId = __Context.CurrentUser.ID;
				string loginName = __Context.CurrentUser.LoginName;
				SPOfficialFileHost sPOfficialFileHost = new SPOfficialFileHost(bCreateUniqueId: false);
				sPOfficialFileHost.OfficialFileUrl = new Uri(Destination);
				try
				{
					sPOfficialFileHost.Action = (SPOfficialFileAction)Enum.Parse(typeof(SPOfficialFileAction), Action);
				}
				catch (ArgumentException)
				{
					throw;
				}
				sPOfficialFileHost.Explanation = Explanation;
				DateTime utcNow = DateTime.UtcNow;
				officialFileResult = listItem.File.SendToOfficialFile(string.Empty, sPOfficialFileHost, loginName, SPOfficialFileSubmissionMode.Workflow, out additionalInformation);
				name = Enum.GetName(typeof(OfficialFileResult), officialFileResult);
				duration = DateTime.UtcNow.Subtract(utcNow);
			}
		}
		catch (SPException)
		{
		}
		finally
		{
			hostInterface.LogToHistoryList(WorkflowInstanceId, SPWorkflowHistoryEventType.WorkflowComment, userId, duration, name, string.Empty, string.Empty);
		}
		return name;
	}

	/// <summary>Initializes a new instance of the Helper class.</summary>
	public Helper()
	{
	}

	/// <summary>Retrieves a list GUID from a specified list name or list identifier (ID).</summary>
	/// <returns>The list GUID.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listNameOrId">A string that represents either the GUID of the Windows SharePoint Services 3.0 list ID or the list name.</param>
	public static Guid GetListGuid(WorkflowContext context, string listNameOrId)
	{
		try
		{
			if (null == context)
			{
				return new Guid(listNameOrId);
			}
			SPWeb web = context.Web;
			if (null == web)
			{
				return new Guid(listNameOrId);
			}
			SPList sPList = null;
			try
			{
				Guid uniqueID = new Guid(listNameOrId);
				sPList = web.Lists[uniqueID];
			}
			catch (FormatException)
			{
				sPList = web.Lists[listNameOrId];
			}
			return sPList.ID;
		}
		catch (Exception)
		{
			return default(Guid);
		}
	}

	public static SPContentTypeId GetDefaultContentTypeId(SPList list)
	{
		SPContentTypeId result = SPContentTypeId.Empty;
		if (list.AllowContentTypes)
		{
			IList<SPContentType> contentTypeOrder = list.RootFolder.ContentTypeOrder;
			if (contentTypeOrder.Count > 0 && contentTypeOrder[0] != null)
			{
				result = contentTypeOrder[0].Id;
			}
		}
		return result;
	}

	internal static string IntValueFromModStatValue(string modstatValue)
	{
		int num = modstatValue.IndexOf(";#");
		if (num > 0)
		{
			return modstatValue.Substring(0, num);
		}
		return modstatValue;
	}

	internal static string QualifiedModStatValueFromIntValue(SPWeb web, string intvalue)
	{
		string text = intvalue.ToString();
		text += ";#";
		CultureInfo cultureInfo = null;
		bool flag = false;
		try
		{
			int language = (int)web.Language;
			if (language != Thread.CurrentThread.CurrentUICulture.LCID)
			{
				cultureInfo = Thread.CurrentThread.CurrentUICulture;
				flag = true;
				Thread.CurrentThread.CurrentUICulture = CultureInfo.GetCultureInfo(language);
			}
			text += SPFieldModStat.TextFieldValueFromValue(intvalue);
		}
		finally
		{
			if (flag && cultureInfo != null)
			{
				Thread.CurrentThread.CurrentUICulture = cultureInfo;
			}
		}
		return text;
	}

	internal static string StringValueFromModStatValue(string modstatValue)
	{
		int num = modstatValue.IndexOf(";#");
		if (num >= 0)
		{
			modstatValue = modstatValue.Substring(num + 2);
		}
		return modstatValue;
	}

	/// <summary>Retrieves the display name value from a specified field.</summary>
	/// <returns>The field display name.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listNameOrId">A string that represents either the GUID of the Windows SharePoint Services 3.0 list identifier (ID) or the list name.</param>
	/// <param name="fieldName">A string that represents the field name from which to retrieve the display name.</param>
	public static string GetFieldDisplayName(WorkflowContext context, string listNameOrId, string fieldName)
	{
		string result = fieldName;
		try
		{
			Guid listGuid = GetListGuid(context, listNameOrId);
			SPList sPList = context.Web.Lists[listGuid];
			if (sPList.HasExternalDataSource)
			{
				throw new NotImplementedException();
			}
			result = sPList.Fields.GetField(fieldName).Title;
		}
		catch (NotImplementedException)
		{
			throw;
		}
		catch
		{
		}
		return result;
	}

	private static object GetFieldValue(WorkflowContext context, Guid listId, int listItem, string fieldName, out SPFieldType type)
	{
		return GetFieldValue(context, listId, new SPItemKey(listItem), fieldName, out type);
	}

	private static object GetFieldValue(WorkflowContext context, Guid listId, SPItemKey listItem, string fieldName, out SPFieldType type)
	{
		SPWeb web = context.Web;
		object obj;
		try
		{
			SPList sPList = web.Lists[listId];
			if (sPList.HasExternalDataSource)
			{
				object[] identifierValues = EntityInstanceIdEncoder.DecodeEntityInstanceId(listItem.Key);
				Identity idEntityInstance = new Identity(identifierValues);
				using (new SPServiceContextNoHttpScope(SPServiceContext.GetContext(sPList.ParentWeb.Site)))
				{
					if (!BdcClientUtil.CheckSupportedAuthConfiguration(sPList.DataSource.LobSystemInstance))
					{
						ULS.SendTraceTag(1731604589u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "The security configuration of the LobSystemInstance does not permit running a workflow activity. Use Secure Store credentials for this LobSystemInstance to enable this scenario.");
						throw new NotSupportedException();
					}
					obj = sPList.DataSource.GetFieldValue(idEntityInstance, fieldName);
					type = sPList.Fields.GetField(fieldName).Type;
					if (type == SPFieldType.DateTime && obj is DateTime)
					{
						obj = ConvertDateTimeToLocal(context, (DateTime)obj);
					}
				}
			}
			else
			{
				SPListItem listItem2 = context.GetListItem(sPList, listItem);
				obj = listItem2[fieldName];
				type = listItem2.Fields.GetField(fieldName).Type;
				if (type == SPFieldType.DateTime)
				{
					DateTime value = (DateTime)obj;
					bool flag = 1 == 0;
					obj = DateTime.SpecifyKind(value, DateTimeKind.Local);
				}
				else if (type == SPFieldType.ModStat && obj != null)
				{
					obj = QualifiedModStatValueFromIntValue(web, obj.ToString());
				}
			}
		}
		catch (NotImplementedException)
		{
			throw;
		}
		catch
		{
			obj = null;
			type = SPFieldType.Invalid;
		}
		return obj;
	}

	private static SPField GetField(WorkflowContext context, Guid listId, string fieldName)
	{
		try
		{
			return GetField(context.Web.Lists[listId], fieldName);
		}
		catch (NotImplementedException)
		{
			throw;
		}
		catch
		{
			return null;
		}
	}

	internal static SPField GetField(SPList list, string fieldName)
	{
		try
		{
			if (list.HasExternalDataSource)
			{
				throw new NotImplementedException();
			}
			return list.Fields.GetField(fieldName);
		}
		catch (NotImplementedException)
		{
			throw;
		}
		catch
		{
			return null;
		}
	}

	internal static SPFieldType GetFieldType(WorkflowContext context, Guid listId, string fieldName)
	{
		SPField field = GetField(context, listId, fieldName);
		if (null == field)
		{
			return SPFieldType.Invalid;
		}
		return field.Type;
	}

	public static string ResolveUserField(WorkflowContext context, object fvalue)
	{
		if (fvalue is string fieldAsString)
		{
			return ResolveUserField(context, fieldAsString);
		}
		if (fvalue is IList)
		{
			return ResolveUserField(context, (IList)fvalue);
		}
		if (fvalue is SPUser)
		{
			return ResolveUserField((SPUser)fvalue);
		}
		return null;
	}

	private static SPUser GetUserById(WorkflowContext context, int id)
	{
		if (id <= 0)
		{
			return null;
		}
		if (id == context.SUSite.SystemAccount.ID)
		{
			return context.SUSite.SystemAccount;
		}
		return context.Web.SiteUsers.GetByID(id);
	}

	private static string ResolveUserField(WorkflowContext context, string fieldAsString)
	{
		string text = null;
		int num = fieldAsString.IndexOf(';');
		try
		{
			string s = fieldAsString.Substring(0, num);
			text = GetUserById(context, int.Parse(s)).LoginName;
		}
		catch (Exception)
		{
			if (num < 0)
			{
				return fieldAsString;
			}
			if (fieldAsString.IndexOf(";#") == num)
			{
				return fieldAsString.Substring(num + 2);
			}
			return fieldAsString;
		}
		return text;
	}

	private static string ResolveUserField(WorkflowContext context, IList list)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (object item in list)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append("; ");
			}
			stringBuilder.Append(ResolveUserField(context, item.ToString()));
		}
		return stringBuilder.ToString();
	}

	private static string ResolveUserField(SPUser user)
	{
		return user.LoginName;
	}

	private static SPQuery GenerateFindValueQuery(WorkflowContext context, string fieldNameInExternal, object fvalue, SPFieldType ftype)
	{
		string text = "<Where><Eq><FieldRef Name=\"" + fieldNameInExternal;
		text += "\"/><Value Type=\"";
		text += ftype;
		text += "\">";
		if (null != fvalue)
		{
			if (ftype == SPFieldType.DateTime && fvalue is DateTime)
			{
				text += SPUtility.CreateISO8601DateTimeFromSystemDateTime((DateTime)fvalue);
			}
			else if (ftype == SPFieldType.Boolean || ftype == SPFieldType.Attachments)
			{
				bool flag = false;
				if (fvalue is bool)
				{
					flag = (bool)fvalue;
				}
				else if (fvalue is string)
				{
					flag = bool.Parse((string)fvalue);
				}
				text += (flag ? "1" : "0");
			}
			else
			{
				switch (ftype)
				{
				case SPFieldType.User:
				{
					string text2 = ResolveToDisplayName(context, fvalue);
					text = (string.IsNullOrEmpty(text2) ? (text + fvalue.ToString()) : (text + text2.ToString()));
					break;
				}
				case SPFieldType.ModStat:
					if (fvalue != null)
					{
						text += StringValueFromModStatValue(fvalue.ToString());
					}
					break;
				default:
					text += fvalue.ToString();
					break;
				}
			}
		}
		text += "</Value></Eq></Where>";
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = text;
		sPQuery.ViewAttributes = "Scope=\"RecursiveAll\" ModerationType=\"Moderator\"";
		return sPQuery;
	}

	public static DateTime MinimumSharePointDate()
	{
		return new DateTime(1900, 1, 1, 0, 0, 0);
	}

	/// <summary>Verifies that a word or words are included in the title of a specified Windows SharePoint Services 3.0 list item.</summary>
	/// <returns>true if the word pattern is contained in the title field; otherwise the value is false.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list. May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="words">A string that contains the word or group of words to be verified.</param>
	public static bool WordsInTitle(WorkflowContext context, string listId, int listItem, string words)
	{
		return WordsInTitle(context, listId, new SPItemKey(listItem), words);
	}

	public static bool WordsInTitle(WorkflowContext context, string listId, SPItemKey listItem, string words)
	{
		return LookupString(context, listId, listItem, "Title")?.Contains(words) ?? false;
	}

	/// <summary>Verifies whether a Windows SharePoint Services 3.0 list item has been modified within a specified date range.</summary>
	/// <returns>true if the modified date falls within the specified date range; otherwise the value is false.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="first">A DateTime object that specifies the starting date of the date range.</param>
	/// <param name="second">A DateTime object that specifies the ending date of the date range.</param>
	public static bool ModifiedInRange(WorkflowContext context, string listId, int listItem, DateTime first, DateTime second)
	{
		return ModifiedInRange(context, listId, new SPItemKey(listItem), first, second);
	}

	public static bool ModifiedInRange(WorkflowContext context, string listId, SPItemKey listItem, DateTime first, DateTime second)
	{
		first = ConvertDateTimeToLocal(context, first);
		second = ConvertDateTimeToLocal(context, second);
		DateTime dtOrig = LookupDateTime(context, listId, listItem, "Modified");
		dtOrig = ConvertDateTimeToLocal(context, dtOrig);
		if (first < second)
		{
			return dtOrig >= first && dtOrig <= second;
		}
		return dtOrig >= second && dtOrig <= first;
	}

	/// <summary>Verifies that a specific user was the last person to modify a list item.</summary>
	/// <returns>true if the logon name matches the value of the Editor field; otherwise the value is false.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="name">A string that represents the logon name of the user who must be verified.</param>
	public static bool ModifiedBy(WorkflowContext context, string listId, int listItem, string name)
	{
		return ModifiedBy(context, listId, new SPItemKey(listItem), name);
	}

	public static bool ModifiedBy(WorkflowContext context, string listId, SPItemKey listItem, string name)
	{
		string text = LookupUser(context, listId, listItem, "Editor");
		return text != null && text == ResolveUsernameOrNull(context, name);
	}

	public static bool IsValidUser(WorkflowContext context, string listId, SPItemKey listItem, string name)
	{
		return null != ResolveUsernameOrNull(context, name);
	}

	/// <summary>Retrieves a list of Windows SharePoint Services 3.0 list items that are created within a range of specified dates.</summary>
	/// <returns>true if the Windows SharePoint Services 3.0 list item provided was created within the specified date range; otherwise the value is false.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="first">A DateTime object that specifies the starting date of the date range.</param>
	/// <param name="second">A DateTime object that specifies the ending date of the date range.</param>
	public static bool CreatedInRange(WorkflowContext context, string listId, int listItem, DateTime first, DateTime second)
	{
		return CreatedInRange(context, listId, new SPItemKey(listItem), first, second);
	}

	public static bool CreatedInRange(WorkflowContext context, string listId, SPItemKey listItem, DateTime first, DateTime second)
	{
		first = ConvertDateTimeToLocal(context, first);
		second = ConvertDateTimeToLocal(context, second);
		DateTime dtOrig = LookupDateTime(context, listId, listItem, "Created");
		dtOrig = ConvertDateTimeToLocal(context, dtOrig);
		if (first < second)
		{
			return dtOrig >= first && dtOrig <= second;
		}
		return dtOrig >= second && dtOrig <= first;
	}

	/// <summary>Finds the creator of the specified Windows SharePoint Services 3.0 list item and compares it to a specified name.</summary>
	/// <returns>true if the name provided matches the creator of the list item; otherwise the value is false.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="name">A name that is compared with the <paramref name="CreatedBy" /> field of the Windows SharePoint Services 3.0 list item. The name provided in this field is compared to the SPUser.LoginName property for the user who created the item.</param>
	public static bool CreatedBy(WorkflowContext context, string listId, int listItem, string name)
	{
		return CreatedBy(context, listId, new SPItemKey(listItem), name);
	}

	public static bool CreatedBy(WorkflowContext context, string listId, SPItemKey listItem, string name)
	{
		string text = LookupUser(context, listId, listItem, "Author");
		string text2 = ResolveUsernameOrNull(context, name);
		return text == text2;
	}

	/// <summary>Checks the DocIcon field of a specified Windows SharePoint Services 3.0 list item for a specified document type.</summary>
	/// <returns>true if the file type name matches the DocIcon field value; otherwise the value is false.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="name">A string that represents the document type.</param>
	public static bool FileTypeIs(WorkflowContext context, string listId, int listItem, string name)
	{
		return FileTypeIs(context, listId, new SPItemKey(listItem), name);
	}

	public static bool FileTypeIs(WorkflowContext context, string listId, SPItemKey listItem, string name)
	{
		string text = LookupString(context, listId, listItem, "DocIcon");
		return text != null && text == name;
	}

	/// <summary>Verifies that a specified Windows SharePoint Services 3.0 list item is within a specified size range.</summary>
	/// <returns>true if the file size is within the stated range; otherwise the value is false.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID). May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="lower">A double value that represents the lower bound file size, in kilobytes.</param>
	/// <param name="upper">A double value that represents the upper-bound file size, in kilobytes.</param>
	public static bool FileSizeIs(WorkflowContext context, string listId, int listItem, double lower, double upper)
	{
		return FileSizeIs(context, listId, new SPItemKey(listItem), lower, upper);
	}

	public static bool FileSizeIs(WorkflowContext context, string listId, SPItemKey listItem, double lower, double upper)
	{
		double num = ((lower < upper) ? lower : upper);
		double num2 = ((lower < upper) ? upper : lower);
		int num3 = LookupInt(context, listId, listItem, "File_x0020_Size");
		return (double)num3 >= num * 1024.0 && (double)num3 <= num2 * 1024.0;
	}

	private static bool CompareAsDouble(string comparison, double lhs, double rhs)
	{
		return CompareAsDouble(null, comparison, lhs, rhs);
	}

	private static bool CompareAsDouble(WorkflowContext context, string comparison, double lhs, double rhs)
	{
		return comparison switch
		{
			"Equal" => lhs == rhs, 
			"NotEqual" => lhs != rhs, 
			"GreaterThan" => lhs > rhs, 
			"GreaterThanOrEqual" => lhs >= rhs, 
			"LessThan" => lhs < rhs, 
			"LessThanOrEqual" => lhs <= rhs, 
			_ => false, 
		};
	}

	private static bool CompareAsInt(string comparison, int lhs, int rhs)
	{
		return CompareAsInt(null, comparison, lhs, rhs);
	}

	private static bool CompareAsInt(WorkflowContext context, string comparison, int lhs, int rhs)
	{
		return comparison switch
		{
			"Equal" => lhs == rhs, 
			"NotEqual" => lhs != rhs, 
			"GreaterThan" => lhs > rhs, 
			"GreaterThanOrEqual" => lhs >= rhs, 
			"LessThan" => lhs < rhs, 
			"LessThanOrEqual" => lhs <= rhs, 
			_ => false, 
		};
	}

	private static bool CompareAsUint(string comparison, uint lhs, uint rhs)
	{
		return CompareAsUint(null, comparison, lhs, rhs);
	}

	private static bool CompareAsUint(WorkflowContext context, string comparison, uint lhs, uint rhs)
	{
		return comparison switch
		{
			"Equal" => lhs == rhs, 
			"NotEqual" => lhs != rhs, 
			"GreaterThan" => lhs > rhs, 
			"GreaterThanOrEqual" => lhs >= rhs, 
			"LessThan" => lhs < rhs, 
			"LessThanOrEqual" => lhs <= rhs, 
			_ => false, 
		};
	}

	private static bool CompareAsDateTime(string comparison, DateTime lhs, DateTime rhs)
	{
		return CompareAsDateTime(null, comparison, lhs, rhs);
	}

	private static bool CompareAsDateTime(WorkflowContext context, string comparison, DateTime lhs, DateTime rhs)
	{
		lhs = ConvertDateTimeToLocal(context, lhs);
		rhs = ConvertDateTimeToLocal(context, rhs);
		return comparison switch
		{
			"Equal" => lhs == rhs, 
			"NotEqual" => lhs != rhs, 
			"EqualNoTime" => lhs.Date == rhs.Date, 
			"NotEqualNoTime" => lhs.Date != rhs.Date, 
			"GreaterThan" => lhs > rhs, 
			"GreaterThanOrEqual" => lhs >= rhs, 
			"LessThan" => lhs < rhs, 
			"LessThanOrEqual" => lhs <= rhs, 
			_ => false, 
		};
	}

	internal static DateTime ConvertDateTimeToLocal(WorkflowContext context, DateTime dtOrig)
	{
		return ConvertDateTimeToLocal(context, dtOrig, useUserRegionalSettings: false);
	}

	internal static DateTime ConvertDateTimeToLocal(WorkflowContext context, DateTime dtOrig, bool useUserRegionalSettings)
	{
		if (dtOrig.Kind == DateTimeKind.Local || dtOrig == DateTime.MinValue)
		{
			return dtOrig;
		}
		if (context == null)
		{
			return dtOrig.ToLocalTime();
		}
		DateTime value = ((!useUserRegionalSettings || context.CurrentUser == null || context.CurrentUser.RegionalSettings == null) ? context.Web.RegionalSettings.TimeZone.UTCToLocalTime(dtOrig) : context.CurrentUser.RegionalSettings.TimeZone.UTCToLocalTime(dtOrig));
		return DateTime.SpecifyKind(value, DateTimeKind.Local);
	}

	internal static DateTime ConvertDateTimeToUtc(WorkflowContext context, DateTime dtOrig)
	{
		if (dtOrig.Kind != DateTimeKind.Local || dtOrig == DateTime.MinValue)
		{
			return dtOrig;
		}
		if (context == null)
		{
			return dtOrig.ToUniversalTime();
		}
		DateTime value = context.Web.RegionalSettings.TimeZone.LocalTimeToUTC(dtOrig);
		return DateTime.SpecifyKind(value, DateTimeKind.Utc);
	}

	private static bool CompareAsStringOne(string comparison, string lhs, string rhs)
	{
		return CompareAsStringOne(null, comparison, lhs, rhs);
	}

	private static bool CompareAsStringOne(WorkflowContext context, string comparison, string lhs, string rhs)
	{
		CultureInfo culture = CultureInfo.InvariantCulture;
		if (context != null)
		{
			culture = context.Web.Locale;
		}
		return comparison switch
		{
			"Equal" => 0 == string.Compare(lhs, rhs, ignoreCase: false, culture), 
			"EqualNoCase" => 0 == string.Compare(lhs, rhs, ignoreCase: true, culture), 
			"NotEqual" => 0 != string.Compare(lhs, rhs, ignoreCase: false, culture), 
			"NotEqualNoCase" => 0 != string.Compare(lhs, rhs, ignoreCase: true, culture), 
			"StartsWith" => rhs.Length == 0 || lhs.StartsWith(rhs, ignoreCase: false, culture), 
			"NotStartsWith" => rhs.Length != 0 && !lhs.StartsWith(rhs, ignoreCase: false, culture), 
			"EndsWith" => rhs.Length == 0 || lhs.EndsWith(rhs, ignoreCase: false, culture), 
			"NotEndsWith" => rhs.Length != 0 && !lhs.EndsWith(rhs, ignoreCase: false, culture), 
			"Contains" => rhs.Length == 0 || lhs.IndexOf(rhs) >= 0, 
			"NotContains" => rhs.Length != 0 && lhs.IndexOf(rhs) < 0, 
			"ContainsNoCase" => rhs.Length == 0 || lhs.IndexOf(rhs, StringComparison.InvariantCultureIgnoreCase) >= 0, 
			"Matches" => Regex.IsMatch(lhs, rhs), 
			"IsEmpty" => lhs == null || 0 == lhs.Length, 
			_ => false, 
		};
	}

	private static int opAt(string str, string op, out int opLength)
	{
		opLength = 0;
		int num = str.IndexOf(op);
		if (num >= 0)
		{
			opLength = op.Length;
			if (num > 0 && ' ' == str[num - 1])
			{
				num--;
				opLength++;
			}
			int num2 = num + opLength;
			if (num2 < str.Length - 1 && ' ' == str[num2])
			{
				opLength++;
			}
		}
		return num;
	}

	private static bool CompareAsString(string comparison, string lhs, string rhs)
	{
		return CompareAsString(null, comparison, lhs, rhs);
	}

	private static bool CompareAsString(WorkflowContext context, string comparison, string lhs, string rhs)
	{
		if ("IsEmpty" == comparison)
		{
			return 0 == lhs.Length;
		}
		if ("NotIsEmpty" == comparison)
		{
			return 0 != lhs.Length;
		}
		if ("Matches" == comparison || rhs.Length < 2)
		{
			return CompareAsStringOne(comparison, lhs, rhs);
		}
		bool flag = false;
		bool flag2 = true;
		string text = rhs;
		while (text.Length > 0)
		{
			int num = -1;
			int num2 = -1;
			int opLength = 0;
			int num3 = opAt(text, "||", out opLength);
			int opLength2 = 0;
			int num4 = opAt(text, "&&", out opLength2);
			if (num4 > 0 && (-1 == num3 || num4 < num3))
			{
				num = num4;
				num2 = opLength2;
			}
			else if (num3 > 0)
			{
				num = num3;
				num2 = opLength;
			}
			else
			{
				num = text.Length;
			}
			flag = ((!flag2) ? (flag & CompareAsStringOne(comparison, lhs, text.Substring(0, num))) : (flag | CompareAsStringOne(comparison, lhs, text.Substring(0, num))));
			if (num == text.Length)
			{
				break;
			}
			flag2 = num == num3;
			text = text.Substring(num + num2);
		}
		return flag;
	}

	/// <summary>Compares two objects by using a string that represents an evaluation operator and the WorkflowContext, in order to retrieve properties from the active workflow instance.</summary>
	/// <returns>true if values are equal; otherwise the value is false.</returns>
	/// <param name="comparison">A string that represents a comparison operator.OperatorDescriptionEqualCompares lhsValue and rhsValue, matching their case, and using culture-specific information to determine equality (exact match).EqualNoCaseCompares lhsValue and rhsValue, ignoring their case, and using culture-specific information to determine equality (exact match).NotEqualCompares lhsValue and rhsValue, matching their case, and using culture-specific information to determine if they are not equal.NotEqualNoCaseCompares lhsValue and rhsValue, ignoring their case, and using culture-specific information to determine if they are not equal.StartsWithCompares lhsValue and rhsValue to determine whether the beginning of lhsValue matches rhsValue when compared by using current culture information.NotStartsWithCompares lhsValue and rhsValue to determine whether the beginning of lhsValue does not match rhsValue when compared by using current culture information.EndsWithCompares lhsValue and rhsValue to determine whether the end of the lhsValue matches the string that is on the right side of the comparison operator. These are compared by using current culture information.NotEndsWithCompares lhsValue and rhsValue to determine whether the end of the lhsValue does not match the string that is on the right side of the comparison operator. These are compared by using current culture information.ContainsCompares lhsValue and rhsValue to determine if lhsValue contains any or all of the rhsValue.NotContainsCompares lhsValue and rhsValue to determine if lhsValue does not contain any or all of the rhsValue.ContainsNoCaseCompares lhsValue and rhsValue to determine if lhsValue contains any or all of the rhsValue. Uses the invariant culture and ignores the case of the strings that are being compared.MatchesDetermines whether the two supplied values contain a pattern match.IsEmptyReturns true if lhsValue is found to be null, or its length is zero.</param>
	/// <param name="lhsValue">The value on the left side of the equation that is evaluated during the execution of the Compare method.</param>
	/// <param name="rhsValue">The value on the right side of the equation that is evaluated during the execution of the Compare method.</param>
	public static bool Compare(string comparison, object lhsValue, object rhsValue)
	{
		return Compare(null, comparison, lhsValue, rhsValue);
	}

	/// <summary>Compares two objects by using a string that represents an evaluation operator and the WorkflowContext, in order to retrieve properties from the active workflow instance.</summary>
	/// <returns>true if values are equal; otherwise the value is false.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="comparison">A string that represents a comparison operator.OperatorDescriptionEqualCompares lhsValue and rhsValue, matching their case, and using culture-specific information to determine equality (exact match).EqualNoCaseCompares lhsValue and rhsValue, ignoring their case, and using culture-specific information to determine equality (exact match).NotEqualCompares lhsValue and rhsValue, matching their case, and using culture-specific information to determine if they are not equal.NotEqualNoCaseCompares lhsValue and rhsValue, ignoring their case, and using culture-specific information to determine if they are not equal.StartsWithCompares lhsValue and rhsValue to determine whether the beginning of lhsValue matches rhsValue when compared by using current culture information.NotStartsWithCompares lhsValue and rhsValue to determine whether the beginning of lhsValue does not match rhsValue when compared by using current culture information.EndsWithCompares lhsValue and rhsValue to determine whether the end of the lhsValue matches the string that is on the right side of the comparison operator. These are compared by using current culture information.NotEndsWithCompares lhsValue and rhsValue to determine whether the end of the lhsValue does not match the string that is on the right side of the comparison operator. These are compared by using current culture information.ContainsCompares lhsValue and rhsValue to determine if lhsValue contains any or all of the rhsValue.NotContainsCompares lhsValue and rhsValue to determine if lhsValue does not contain any or all of the rhsValue.ContainsNoCaseCompares lhsValue and rhsValue to determine if lhsValue contains any or all of the rhsValue. Uses the invariant culture and ignores the case of the strings being compared.MatchesDetermines whether the two supplied values contain a pattern match.IsEmptyReturns true if lhsValue is found to be null, or its length is zero.</param>
	/// <param name="lhsValue">The value on the left side of the equation, which is evaluated during the execution of the Compare method.</param>
	/// <param name="rhsValue">The value on the right side of the equation, which is evaluated during the execution of the Compare method.</param>
	public static bool Compare(WorkflowContext context, string comparison, object lhsValue, object rhsValue)
	{
		bool result = false;
		try
		{
			if (comparison == "IsNull")
			{
				return lhsValue == null;
			}
			if (comparison == "NotIsNull")
			{
				return lhsValue != null;
			}
			if (null == lhsValue)
			{
				if (comparison == "IsEmpty")
				{
					return true;
				}
				if (comparison == "NotIsEmpty")
				{
					return false;
				}
				if (rhsValue == null)
				{
					return comparison == "Equal";
				}
				return comparison == "NotEqual";
			}
			if (null == rhsValue)
			{
				if (!(comparison == "IsEmpty") && !(comparison == "NotIsEmpty"))
				{
					return comparison == "NotEqual";
				}
				rhsValue = "";
			}
			Debug.Assert(lhsValue != null && null != rhsValue);
			if (lhsValue is Enum)
			{
				lhsValue = lhsValue.ToString();
			}
			if (lhsValue is double lhs)
			{
				double rhs = (double)rhsValue;
				result = CompareAsDouble(context, comparison, lhs, rhs);
			}
			else if (lhsValue is uint lhs2)
			{
				uint rhs2 = (uint)rhsValue;
				result = CompareAsUint(context, comparison, lhs2, rhs2);
			}
			else if (lhsValue is int lhs3)
			{
				int rhs3 = (int)rhsValue;
				result = CompareAsInt(context, comparison, lhs3, rhs3);
			}
			else if (lhsValue is DateTime lhs4)
			{
				DateTime rhs4 = (DateTime)rhsValue;
				result = CompareAsDateTime(context, comparison, lhs4, rhs4);
			}
			else if (lhsValue is string)
			{
				string lhs5 = ((lhsValue is string) ? ((string)lhsValue) : lhsValue.ToString());
				string rhs5 = ((rhsValue is string) ? ((string)rhsValue) : rhsValue.ToString());
				result = CompareAsString(context, comparison, lhs5, rhs5);
			}
			else if (comparison == "Equal")
			{
				result = lhsValue.Equals(rhsValue);
			}
			else if (comparison == "NotEqual")
			{
				result = !lhsValue.Equals(rhsValue);
			}
		}
		catch (Exception)
		{
		}
		return result;
	}

	/// <summary>Compares a Windows SharePoint Services 3.0 list item field value to a specified value when the list GUID or name is known. </summary>
	/// <returns>true if value matches that found in the specified field; otherwise the value is false.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContex" />t object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listIdOrName">A string that represents the GUID of the Windows SharePoint Services 3.0 list identifier (ID) or the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that contains the name of the field in the list that you want to retrieve for comparison.</param>
	/// <param name="comparison">A string that represents a comparison operator.</param>
	/// <param name="value">An object that contains the value to compare with the value found in the specified field.</param>
	public static bool TestListItem(WorkflowContext context, string listIdOrName, int listItem, string fieldName, string comparison, object value)
	{
		return TestListItem(context, listIdOrName, new SPItemKey(listItem), fieldName, comparison, value);
	}

	public static bool TestListItem(WorkflowContext context, string listIdOrName, SPItemKey listItem, string fieldName, string comparison, object value)
	{
		return TestListItem(context, GetListGuid(context, listIdOrName), listItem, fieldName, comparison, value);
	}

	/// <summary>Compares a Windows SharePoint Services 3.0 list item field value to a specified value when the list GUID is known. </summary>
	/// <returns>true if value matches that found in the specified field; otherwise the value is false.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="listId">A string that represents the GUID of the Windows SharePoint Services 3.0 list. May also be the display name of the list.</param>
	/// <param name="listItem">An integer that represents the Windows SharePoint Services 3.0 list item in a specified list.</param>
	/// <param name="fieldName">A string that contains the name of the field in the list that you want to retrieve for comparison.</param>
	/// <param name="comparison">A string that represents a comparison operator.</param>
	/// <param name="value">An object that contains the value to compare with the value found in the specified field.</param>
	public static bool TestListItem(WorkflowContext context, Guid listId, int listItem, string fieldName, string comparison, object value)
	{
		return TestListItem(context, listId, new SPItemKey(listItem), fieldName, comparison, value);
	}

	public static bool TestListItem(WorkflowContext context, Guid listId, SPItemKey listItem, string fieldName, string comparison, object value)
	{
		bool flag = false;
		object obj = null;
		SPFieldType type = GetFieldType(context, listId, fieldName);
		obj = ((!(value is string) || LooksLikeInternal(type, (string)value)) ? GetFieldValue(context, listId, listItem, fieldName, out type) : LookupFriendlyString(context, listId, listItem, fieldName));
		if (null == obj)
		{
			if (comparison == "IsNull" || comparison == "IsEmpty")
			{
				return true;
			}
			if (value == null)
			{
				return comparison == "Equal";
			}
			return comparison == "NotEqual";
		}
		if (null == value && comparison != "IsNull" && comparison != "IsEmpty")
		{
			return comparison == "NotEqual";
		}
		int result = -1;
		int result2 = -1;
		if (type == SPFieldType.ModStat && (comparison == "Equal" || comparison == "NotEqual") && int.TryParse(IntValueFromModStatValue(obj.ToString()), out result) && int.TryParse(IntValueFromModStatValue(value.ToString()), out result2))
		{
			bool flag2 = result == result2;
			return (comparison == "Equal") ? flag2 : (!flag2);
		}
		CultureInfo provider = CultureInfo.InvariantCulture;
		if (context != null)
		{
			provider = CurrentCulture(context);
		}
		if (obj is uint)
		{
			uint rhs = uint.Parse(value.ToString(), provider);
			uint lhs = (uint)obj;
			flag = CompareAsUint(context, comparison, lhs, rhs);
		}
		else if (obj is int)
		{
			int rhs2 = int.Parse(value.ToString());
			int lhs2 = (int)obj;
			flag = CompareAsInt(context, comparison, lhs2, rhs2);
		}
		else if (obj is double)
		{
			double rhs3 = double.Parse(value.ToString(), provider);
			double lhs3 = (double)obj;
			flag = CompareAsDouble(context, comparison, lhs3, rhs3);
		}
		else if (obj is DateTime)
		{
			DateTime rhs4 = ((value is DateTime) ? ((DateTime)value) : DateTime.Parse(value.ToString(), provider));
			DateTime lhs4 = (DateTime)obj;
			flag = CompareAsDateTime(context, comparison, lhs4, rhs4);
		}
		else
		{
			string rhs5 = ((value is string) ? ((string)value) : value.ToString());
			string lhs5 = ((obj is string) ? ((string)obj) : obj.ToString());
			flag = CompareAsString(context, comparison, lhs5, rhs5);
		}
		return flag;
	}

	/// <summary>Verifies whether a specified file exists in a specified Windows SharePoint Services 3.0 Web site.</summary>
	/// <returns>true if the file exists; otherwise the value is false.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="strUrl">A string that contains the URL for the file.</param>
	public static bool FileExistInWeb(WorkflowContext context, string strUrl)
	{
		SPWeb web = context.Web;
		try
		{
			SPFile file = web.GetFile(strUrl);
			if (file.Exists)
			{
				return true;
			}
		}
		catch (Exception)
		{
		}
		return false;
	}

	private static string EnsureLooksLikeLoginName(object value)
	{
		if (value is string)
		{
			return (string)value;
		}
		if (value is SPUser)
		{
			return ((SPUser)value).LoginName;
		}
		return value.ToString();
	}

	public static string ResolveUsernameOrNull(WorkflowContext context, string username)
	{
		username = username.Trim();
		if (null == context)
		{
			return null;
		}
		SPWeb sPWeb = null;
		sPWeb = context.SUWeb;
		if (null == sPWeb)
		{
			return null;
		}
		SPUserCollection siteUsers = sPWeb.SiteUsers;
		if (null == siteUsers)
		{
			return null;
		}
		try
		{
			SPUser sPUser = siteUsers[username];
			if (sPUser != null && !string.IsNullOrEmpty(sPUser.LoginName))
			{
				return sPUser.LoginName;
			}
		}
		catch (SPException)
		{
		}
		SPGroupCollection siteGroups = sPWeb.SiteGroups;
		SPGroup sPGroup = null;
		try
		{
			sPGroup = siteGroups[username];
		}
		catch (SPException)
		{
		}
		if (sPGroup != null && !string.IsNullOrEmpty(sPGroup.Name))
		{
			return sPGroup.Name;
		}
		try
		{
			SPPrincipalInfo sPPrincipalInfo = ResolveSPPrincipalInfoFromString(context, username);
			if (sPPrincipalInfo != null && !string.IsNullOrEmpty(sPPrincipalInfo.LoginName))
			{
				return sPPrincipalInfo.LoginName;
			}
		}
		catch (Exception)
		{
		}
		return null;
	}

	/// <summary>Retrieves an e-mail name or a list of e-mail names of all users associated with the Windows SharePoint Services 3.0 web object found in the WorkflowContext.Web property.</summary>
	/// <returns>A list of semicolon delimited e-mail addresses.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="username">A string that represents the user logon name.</param>
	public static string ResolveToEmailName(WorkflowContext context, string username)
	{
		username = username.Trim();
		if (null == context)
		{
			return username;
		}
		SPWeb sPWeb = null;
		sPWeb = context.SUWeb;
		if (null == sPWeb)
		{
			return username;
		}
		SPUserCollection siteUsers = sPWeb.SiteUsers;
		try
		{
			SPUser sPUser = siteUsers[username];
			if (sPUser != null && !string.IsNullOrEmpty(sPUser.Email))
			{
				return sPUser.Email;
			}
		}
		catch (SPException)
		{
		}
		SPGroupCollection siteGroups = sPWeb.SiteGroups;
		SPGroup sPGroup = null;
		try
		{
			sPGroup = siteGroups[username];
		}
		catch (SPException)
		{
		}
		if (sPGroup != null)
		{
			string text = sPGroup.DistributionGroupAlias;
			if (text == null || text.Length == 0)
			{
				StringBuilder stringBuilder = new StringBuilder();
				siteUsers = sPGroup.Users;
				for (int i = 0; i < sPGroup.Users.Count; i++)
				{
					if (i > 0)
					{
						stringBuilder.Append(";");
					}
					stringBuilder.Append(sPGroup.Users[i].Email);
				}
				text = stringBuilder.ToString();
			}
			return text;
		}
		try
		{
			SPPrincipalInfo sPPrincipalInfo = ResolveSPPrincipalInfoFromString(context, username);
			if (sPPrincipalInfo != null)
			{
				return sPPrincipalInfo.Email;
			}
		}
		catch
		{
		}
		return username;
	}

	internal static bool ResolveToUserNameInternal(WorkflowContext context, string emailAddress, out SPPrincipalInfo principal)
	{
		principal = null;
		try
		{
			principal = ResolveSPPrincipalInfoFromString(context, emailAddress);
			if (principal == null)
			{
				return false;
			}
			if (principal.PrincipalId == -1 && context != null && (principal.PrincipalType == SPPrincipalType.User || principal.PrincipalType == SPPrincipalType.SecurityGroup))
			{
				context.SUWeb.SiteUsers.Add(principal.LoginName, principal.Email, principal.DisplayName, null);
			}
		}
		catch
		{
			return false;
		}
		return true;
	}

	/// <summary>Retrieves the user name of a Windows SharePoint Services 3.0 user when the e-mail address is supplied.</summary>
	/// <returns>The logon name of the user with the specified e-mail address.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="emailAddress">An e-mail address of a specified user.</param>
	public static string ResolveToUserName(WorkflowContext context, string emailAddress)
	{
		if (emailAddress == null)
		{
			return string.Empty;
		}
		if (ResolveToUserNameInternal(context, emailAddress, out var principal))
		{
			return principal.LoginName;
		}
		return emailAddress;
	}

	/// <summary>Retrieves the display name of a user that is contained in a Windows SharePoint Services 3.0 user field.</summary>
	/// <returns>The display name of the user.</returns>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="userNameObj">An object that represents the value of a SPFieldType.User field.</param>
	public static string ResolveToDisplayName(WorkflowContext context, object userNameObj)
	{
		if (userNameObj == null)
		{
			return string.Empty;
		}
		string text = userNameObj.ToString();
		try
		{
			SPPrincipalInfo sPPrincipalInfo = ResolveSPPrincipalInfoFromString(context, text);
			if (sPPrincipalInfo != null)
			{
				return sPPrincipalInfo.DisplayName;
			}
		}
		catch (Exception)
		{
		}
		return text;
	}

	private static SPPrincipalInfo ResolveSPPrincipalInfoFromString(WorkflowContext context, string resolveFromString)
	{
		SPPrincipalInfo sPPrincipalInfo = null;
		if (context != null && context.SUWeb != null)
		{
			return SPUtility.ResolvePrincipal(context.SUWeb, resolveFromString, SPPrincipalType.All, SPPrincipalSource.All, null, inputIsEmailOnly: false);
		}
		return SPUtility.ResolveWindowsPrincipal(null, resolveFromString, SPPrincipalType.All, inputIsEmailOnly: true);
	}

	public static int GetUserId(WorkflowContext context, object userNameObj)
	{
		try
		{
			return context.Web.AllUsers[(string)userNameObj].ID;
		}
		catch (InvalidCastException)
		{
			return -1;
		}
		catch (SPException)
		{
			return -1;
		}
	}

	public static CultureInfo CurrentCulture(WorkflowContext context)
	{
		if (context != null)
		{
			return context.Web.Locale;
		}
		return CultureInfo.CurrentCulture;
	}

	public static CultureInfo CurrentUICulture(WorkflowContext context)
	{
		if (context != null)
		{
			return new CultureInfo((int)context.Web.Language, useUserOverride: false);
		}
		return CultureInfo.CurrentUICulture;
	}

	internal static string GetStringValue(string variableName, Activity activity, WorkflowContext context)
	{
		string text = null;
		try
		{
			Type type = activity.GetType();
			FieldInfo field = type.GetField(variableName, BindingFlags.DeclaredOnly | BindingFlags.Instance | BindingFlags.Public);
			object obj = null;
			if (field != null)
			{
				obj = field.GetValue(activity);
			}
			else
			{
				PropertyInfo property = type.GetProperty(variableName, BindingFlags.DeclaredOnly | BindingFlags.Instance | BindingFlags.Public);
				obj = property.GetValue(activity, null);
			}
			text = ToString(context, obj);
		}
		catch (Exception ex)
		{
			text = string.Empty;
			ULS.SendTraceTag(output: (context == null) ? string.Format(CultureInfo.InvariantCulture, "Getting Workflow variable {0} caused an exception: {1}", new object[2]
			{
				variableName,
				ex.ToString()
			}) : string.Format(CultureInfo.InvariantCulture, "Getting Workflow variable {0} in workflow with Workflow Instance ID {1} caused an exception: {2}", new object[3]
			{
				variableName,
				context.WorkflowInstanceId.ToString(),
				ex.ToString()
			}), tagID: 1650814262u, categoryID: ULSCat.msoulscat_WSS_Workflow, level: ULSTraceLevel.Verbose);
		}
		if (null == text)
		{
			text = string.Empty;
			ULS.SendTraceTag(output: (context == null) ? string.Format(CultureInfo.InvariantCulture, "Workflow variable {0} was null when a value was expected.", new object[1] { variableName }) : string.Format(CultureInfo.InvariantCulture, "Workflow variable {0} was null when a value was expected in workflow with Workflow Instance ID {1}.", new object[2]
			{
				variableName,
				context.WorkflowInstanceId.ToString()
			}), tagID: 1650814263u, categoryID: ULSCat.msoulscat_WSS_Workflow, level: ULSTraceLevel.Verbose);
		}
		return text;
	}

	public static string DynamicStringForCondition(WorkflowContext context, Activity activity, string str, params object[] parameters)
	{
		return DynamicStringInternal(context, activity, str, forXml: false, forConditions: true, contextNullOk: false, parameters);
	}

	public static string DynamicStringForXml(WorkflowContext context, Activity activity, string str)
	{
		return DynamicStringInternal(context, activity, str, forXml: true, forConditions: false, contextNullOk: false, new object[0]);
	}

	public static string DynamicString(WorkflowContext context, Activity activity, string str)
	{
		return DynamicStringInternal(context, activity, str, forXml: false, forConditions: false, contextNullOk: false, new object[0]);
	}

	public static string DynamicString(Activity activity, string str)
	{
		return DynamicStringInternal(null, activity, str, forXml: false, forConditions: false, contextNullOk: true, new object[0]);
	}

	private static string DynamicStringInternal(WorkflowContext context, Activity activity, string str, bool forXml, bool forConditions, bool contextNullOk, object[] parameters)
	{
		if ((context == null && !contextNullOk) || activity == null)
		{
			return str;
		}
		Debug.Assert((forConditions && parameters != null) || (!forConditions && (parameters == null || parameters.Length == 0)));
		if (string.IsNullOrEmpty(str))
		{
			return string.Empty;
		}
		Activity activity2 = activity;
		while (activity2.Parent != null)
		{
			activity2 = activity2.Parent;
		}
		CompositeActivity compositeActivity = null;
		if (activity != null)
		{
			compositeActivity = activity.Parent;
		}
		StringBuilder stringBuilder = new StringBuilder(str.Length);
		StringBuilder stringBuilder2 = new StringBuilder(str.Length);
		StringBuilder stringBuilder3 = stringBuilder;
		int num = 0;
		int num2 = str.Length - 1;
		int i;
		for (i = 0; i < num2; i++)
		{
			if (str[i] == '\\')
			{
				stringBuilder3.Append(str[i + 1]);
				i++;
			}
			else if ('[' == str[i] && '%' == str[i + 1])
			{
				stringBuilder2.Length = 0;
				stringBuilder3 = stringBuilder2;
				i++;
			}
			else if (stringBuilder3 == stringBuilder2 && '%' == str[i] && ']' == str[i + 1])
			{
				string text;
				if (forConditions)
				{
					text = parameters[num++].ToString();
				}
				else
				{
					string text2 = stringBuilder2.ToString();
					int num3 = text2.IndexOf('.');
					if (num3 == -1)
					{
						text = GetStringValue(text2, activity2, context);
					}
					else if (compositeActivity != null)
					{
						string activityQualifiedName = text2.Substring(0, num3);
						string variableName = text2.Substring(num3 + 1);
						Activity activityByName = compositeActivity.GetActivityByName(activityQualifiedName, withinThisActivityOnly: false);
						text = GetStringValue(variableName, activityByName, context);
					}
					else
					{
						text = string.Empty;
					}
				}
				if (forXml)
				{
					text = SPHttpUtility.XmlValueEncode(text);
				}
				stringBuilder.Append(text);
				stringBuilder3 = stringBuilder;
				i++;
			}
			else
			{
				stringBuilder3.Append(str[i]);
			}
		}
		if (i == num2)
		{
			stringBuilder.Append(str[i]);
		}
		return stringBuilder.ToString();
	}

	/// <summary>Retrieves a string that represents the value of a specified workflow variable.</summary>
	/// <returns>The value of the specified workflow variable.</returns>
	/// <param name="str">A string that contains the name of the variable whose value you are retrieving from the active workflow instance.</param>
	/// <param name="activity">A workflow activity.</param>
	/// <param name="context">WorkflowContext object that contains properties that are associated with the active workflow instance.</param>
	public static string ProcessStringField(string str, Activity activity, WorkflowContext context)
	{
		StringBuilder stringBuilder = new StringBuilder(str.Length);
		StringBuilder stringBuilder2 = new StringBuilder(str.Length);
		StringBuilder stringBuilder3 = stringBuilder;
		for (int i = 0; i < str.Length; i++)
		{
			if (str[i] == '\\')
			{
				stringBuilder3.Append(str[i + 1]);
				i++;
			}
			else if ('[' == str[i] && '%' == str[i + 1])
			{
				stringBuilder2.Length = 0;
				stringBuilder3 = stringBuilder2;
				i++;
			}
			else if (stringBuilder3 == stringBuilder2 && '%' == str[i] && ']' == str[i + 1])
			{
				stringBuilder.Append(GetStringValue(stringBuilder2.ToString(), activity, context));
				stringBuilder3 = stringBuilder;
				i++;
			}
			else
			{
				stringBuilder3.Append(str[i]);
			}
		}
		return stringBuilder.ToString();
	}

	/// <summary>Retrieves the current system date of a specified Windows SharePoint Services 3.0 list item.</summary>
	/// <returns>The current date of the SPWeb that contains the list item that the workflow instance is running on. This value is expressed in the local server time zone.</returns>
	/// <param name="context">A WorkflowContext object.</param>
	/// <param name="listId">A GUID that represents the Windows SharePoint Services 3.0 list.</param>
	/// <param name="listItem">An integer that represents the specific list item.</param>
	public static DateTime CurrentDate(WorkflowContext context, Guid listId, int listItem)
	{
		return CurrentDate(context, listId, new SPItemKey(listItem));
	}

	public static DateTime CurrentDate(WorkflowContext context, Guid listId, SPItemKey listItem)
	{
		DateTime utcNow = DateTime.UtcNow;
		return ConvertToLocalMidnight(context, utcNow);
	}

	/// <summary>Retrieves the current system date and time.</summary>
	/// <returns>A DateTime object that represents the current system date of the server that is hosting Windows SharePoint Services 3.0.</returns>
	public static DateTime CurrentDate()
	{
		return CurrentDate(null, Guid.Empty, 0);
	}

	private static DateTime ConvertToLocalMidnight(WorkflowContext context, DateTime dateIn)
	{
		dateIn = ConvertDateTimeToLocal(context, dateIn);
		return new DateTime(dateIn.Year, dateIn.Month, dateIn.Day, 0, 0, 0, DateTimeKind.Local);
	}

	/// <summary>Retrieves the current system date of a specified Windows SharePoint Services 3.0 list item either by its GUID or display name.</summary>
	/// <returns>The current system date of the SPWeb containing the list item that the workflow is running on. This value is expressed in the local server time zone.</returns>
	/// <param name="context"></param>
	/// <param name="listIdOrName">A string that represents the Windows SharePoint Services 3.0 list GUID or its display name.</param>
	/// <param name="listItem">An integer that represents the specific list item.</param>
	public static DateTime CurrentDate(WorkflowContext context, string listIdOrName, int listItem)
	{
		return CurrentDate(context, listIdOrName, new SPItemKey(listItem));
	}

	public static DateTime CurrentDate(WorkflowContext context, string listIdOrName, SPItemKey listItem)
	{
		return CurrentDate(context, GetListGuid(context, listIdOrName), listItem);
	}

	/// <summary>Converts a specified object into a string data type.</summary>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="val">An object that contains the value to be converted.</param>
	public static string ToString(WorkflowContext context, object val)
	{
		if (null == val)
		{
			return null;
		}
		if (val is string)
		{
			return (string)val;
		}
		if (val.GetType() == typeof(DateTime))
		{
			DateTime dtOrig = (DateTime)val;
			dtOrig = ConvertDateTimeToLocal(context, dtOrig);
			if (context != null)
			{
				return dtOrig.ToString(CurrentCulture(context));
			}
			return dtOrig.ToString();
		}
		return val.ToString();
	}

	public static ArrayList GetArrayList(WorkflowContext context, params object[] elements)
	{
		return new ArrayList(elements);
	}

	public static DateTime DoubleToDateTimeAsSecondsExceptNull(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (!(val is double))
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		try
		{
			return MinimumSharePointDate().AddSeconds((double)val);
		}
		catch (ArgumentOutOfRangeException)
		{
			throw new CoercionException(context, "CoercionResultExceedsLimits");
		}
	}

	public static DateTime Int32ToDateTimeAsSecondsExceptNull(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (!(val is int))
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		try
		{
			return MinimumSharePointDate().AddSeconds((int)val);
		}
		catch (ArgumentOutOfRangeException)
		{
			throw new CoercionException(context, "CoercionResultExceedsLimits");
		}
	}

	public static DateTime Int64ToDateTimeAsSecondsExceptNull(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (!(val is long))
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		try
		{
			return MinimumSharePointDate().AddSeconds((long)val);
		}
		catch (ArgumentOutOfRangeException)
		{
			throw new CoercionException(context, "CoercionResultExceedsLimits");
		}
	}

	public static double DateTimeToDoubleAsSecondsExceptNull(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (!(val is DateTime))
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		try
		{
			return ((DateTime)val - MinimumSharePointDate()).TotalSeconds;
		}
		catch (ArgumentOutOfRangeException)
		{
			throw new CoercionException(context, "CoercionResultExceedsLimits");
		}
	}

	public static int DateTimeToInt32AsSecondsExceptNull(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (!(val is DateTime))
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
		try
		{
			return (int)((DateTime)val - MinimumSharePointDate()).TotalSeconds;
		}
		catch (ArgumentOutOfRangeException)
		{
			throw new CoercionException(context, "CoercionResultExceedsLimits");
		}
	}

	public static string ToStringExceptNull(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (val is string)
		{
			return (string)val;
		}
		if (val.GetType() == typeof(DateTime))
		{
			DateTime dtOrig = (DateTime)val;
			dtOrig = ConvertDateTimeToLocal(context, dtOrig);
			if (context != null)
			{
				return dtOrig.ToString(CurrentCulture(context));
			}
			return dtOrig.ToString();
		}
		return val.ToString();
	}

	/// <summary>Converts a specified value into a double data type.</summary>
	/// <returns>The specified value converted to a double data type.</returns>
	/// <param name="context">
	///   <paramref name="WorkflowContext" /> object that contains properties that are associated with the active workflow instance.</param>
	/// <param name="val">An object that contains the value to be converted.</param>
	public static double ToDouble(WorkflowContext context, object val)
	{
		if (null == val)
		{
			return 0.0;
		}
		return ToDoubleExceptNull(context, val);
	}

	public static DateTime ToDateTime(WorkflowContext context, object val)
	{
		if (null == val)
		{
			return MinimumSharePointDate();
		}
		return ToDateTimeExceptNull(context, val);
	}

	public static int ToInt32(WorkflowContext context, object val)
	{
		if (null == val)
		{
			return 0;
		}
		return ToInt32ExceptNull(context, val);
	}

	public static SPItemKey ToSPItemKey(WorkflowContext context, object val)
	{
		if (null == val)
		{
			return SPItemKey.Empty;
		}
		return ToSPItemKeyExceptNull(context, val);
	}

	public static double ToDoubleExceptNull(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (val is string)
		{
			try
			{
				return double.Parse((string)val);
			}
			catch (FormatException)
			{
				throw new CoercionException(context, "CoercionIncorrectFormat");
			}
			catch (OverflowException)
			{
				throw new CoercionException(context, "CoercionResultExceedsLimits");
			}
		}
		if (val is bool)
		{
			return ((bool)val) ? 1 : 0;
		}
		if (val is SPItemKey)
		{
			return ((SPItemKey)val).Id;
		}
		if (val is DateTime)
		{
			return DateTimeToDoubleAsSecondsExceptNull(context, val);
		}
		Type type = Type.GetType("System.Double");
		try
		{
			if (type.IsAssignableFrom(val.GetType()))
			{
				return (double)val;
			}
			return (double)TypeDescriptor.GetConverter(val).ConvertTo(val, type);
		}
		catch (InvalidCastException)
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
	}

	public static int ToInt32ExceptNull(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (val is string)
		{
			try
			{
				if (!string.IsNullOrEmpty((string)val) && ((string)val).Contains(";#"))
				{
					SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue((string)val);
					return sPFieldLookupValue.LookupId;
				}
				return int.Parse((string)val);
			}
			catch (FormatException)
			{
				throw new CoercionException(context, "CoercionIncorrectFormat");
			}
			catch (OverflowException)
			{
				throw new CoercionException(context, "CoercionResultExceedsLimits");
			}
			catch (ArgumentException)
			{
				throw new CoercionException(context, "CoercionIncorrectFormat");
			}
		}
		if (val is bool)
		{
			return ((bool)val) ? 1 : 0;
		}
		if (val is SPItemKey)
		{
			return ((SPItemKey)val).Id;
		}
		if (val is DateTime)
		{
			return DateTimeToInt32AsSecondsExceptNull(context, val);
		}
		Type type = Type.GetType("System.Int32");
		try
		{
			if (type.IsAssignableFrom(val.GetType()))
			{
				return (int)val;
			}
			return (int)TypeDescriptor.GetConverter(val).ConvertTo(val, type);
		}
		catch (InvalidCastException)
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
	}

	public static bool ToBooleanExceptNull(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (val is string)
		{
			try
			{
				return bool.Parse((string)val);
			}
			catch (FormatException)
			{
				throw new CoercionException(context, "CoercionIncorrectFormat");
			}
			catch (OverflowException)
			{
				throw new CoercionException(context, "CoercionResultExceedsLimits");
			}
		}
		Type type = Type.GetType("System.Boolean");
		try
		{
			if (type.IsAssignableFrom(val.GetType()))
			{
				return (bool)val;
			}
			return (bool)TypeDescriptor.GetConverter(val).ConvertTo(val, type);
		}
		catch (InvalidCastException)
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
	}

	public static SPItemKey AsSPItemKeyExceptNullNoConvert(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (val is SPItemKey)
		{
			return val as SPItemKey;
		}
		throw new CoercionException(context, "CoercionIncorrectFormat");
	}

	public static SPItemKey ToSPItemKeyExceptNull(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (val is SPItemKey)
		{
			return (SPItemKey)val;
		}
		if (val is int)
		{
			return new SPItemKey((int)val);
		}
		if (val is string)
		{
			return new SPItemKey((string)val);
		}
		throw new CoercionException(context, "CoercionIncorrectFormat");
	}

	public static bool IsNotNullZeroEmptyFalse(WorkflowContext context, object val)
	{
		if (null == val)
		{
			return false;
		}
		if (val is string)
		{
			if (((string)val).Length == 0)
			{
				return false;
			}
			try
			{
				return bool.Parse((string)val);
			}
			catch (FormatException)
			{
				return true;
			}
		}
		if (val is int)
		{
			return (int)val != 0;
		}
		if (val is long)
		{
			return (long)val != 0;
		}
		if (val is double)
		{
			return (double)val != 0.0;
		}
		if (val is DateTime dateTime)
		{
			return dateTime.CompareTo(MinimumSharePointDate()) != 0;
		}
		if (!(val is bool result))
		{
			Debug.Assert(condition: false, "Not all possible types covered!");
			return false;
		}
		return result;
	}

	public static DateTime ToDateTimeExceptNull(WorkflowContext context, object val)
	{
		if (null == val)
		{
			throw new CoercionException(context, "CoercionValueNullMessage");
		}
		if (val is string)
		{
			try
			{
				return DateTime.SpecifyKind(DateTime.Parse((string)val), DateTimeKind.Local);
			}
			catch (FormatException)
			{
				throw new CoercionException(context, "CoercionIncorrectFormat");
			}
			catch (OverflowException)
			{
				throw new CoercionException(context, "CoercionResultExceedsLimits");
			}
		}
		if (val is double)
		{
			return DoubleToDateTimeAsSecondsExceptNull(context, val);
		}
		if (val is int)
		{
			return Int32ToDateTimeAsSecondsExceptNull(context, val);
		}
		if (val is long)
		{
			return Int64ToDateTimeAsSecondsExceptNull(context, val);
		}
		Type typeFromHandle = typeof(DateTime);
		try
		{
			if (typeFromHandle.IsAssignableFrom(val.GetType()))
			{
				return (DateTime)val;
			}
			try
			{
				return (DateTime)TypeDescriptor.GetConverter(val).ConvertTo(val, typeFromHandle);
			}
			catch (NotSupportedException)
			{
				throw new CoercionException(context, "CoercionIncorrectFormat");
			}
		}
		catch (InvalidCastException)
		{
			throw new CoercionException(context, "CoercionIncorrectFormat");
		}
	}

	internal static T GetHostInterface<T>(ActivityExecutionContext provider)
	{
		T val = (T)provider.GetService(typeof(T));
		if (val == null)
		{
			throw new InvalidOperationException();
		}
		return val;
	}

	public static bool ExceptionDoesNotDisableWorkflow(Exception e, ref string message)
	{
		if (e is PersistenceException && e.InnerException != null)
		{
			e = e.InnerException;
		}
		if (e is UnauthorizedAccessException)
		{
			return true;
		}
		if (e is CoercionException)
		{
			message = ((CoercionException)e).Message;
			return true;
		}
		if (e is SPException)
		{
			SPException ex = e as SPException;
			if (ex.ErrorCode == -2130575339 || ex.ErrorCode == -2130575306 || ex.ErrorCode == -2130245362 || ex.ErrorCode == -2147024738 || ex.ErrorCode == -2130575336)
			{
				return true;
			}
		}
		return false;
	}

	internal static void LogError(WorkflowContext context, string outcome, string errorString)
	{
		if (context == null || outcome == null || string.IsNullOrEmpty(errorString))
		{
			throw new ArgumentException();
		}
		SPWorkflow.CreateHistoryEvent(context.Web, WorkflowEnvironment.WorkflowInstanceId, 10, context.CurrentUser, TimeSpan.MinValue, outcome, errorString, string.Empty);
	}
}

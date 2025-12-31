using System;
using System.Reflection;
using System.Security.Permissions;

namespace Microsoft.Office.Server.Search.Extended.Administration.Common;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
internal static class SearchAdminExceptionsToString
{
	internal static string KeywordExceptionToString(this Enum value)
	{
		Type type = value.GetType();
		FieldInfo field = type.GetField(value.ToString());
		Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminExceptionAttribute[] array = field.GetCustomAttributes(typeof(Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminExceptionAttribute), inherit: false) as Microsoft.Office.Server.Search.Extended.Administration.Common.SearchAdminExceptionAttribute[];
		if (array.Length <= 0)
		{
			return null;
		}
		return Microsoft.Office.Server.Search.StringResourceManager.GetStringByStringId(array[0].SearchAdminExceptionString);
	}
}

using System;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Portal.Project;

internal static class Util
{
	public static SPUser GetSPUser(SPListItem item, string strField)
	{
		if (string.IsNullOrEmpty(strField))
		{
			return null;
		}
		SPFieldUser sPFieldUser;
		try
		{
			sPFieldUser = item.Fields.GetFieldByInternalName(strField) as SPFieldUser;
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(137352u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Verbose, "Cannot query the field {0}: {1}", strField, ex.Message);
			return null;
		}
		if (sPFieldUser != null && item[strField] != null && sPFieldUser.GetFieldValue(item[strField].ToString()) is SPFieldUserValue sPFieldUserValue)
		{
			return sPFieldUserValue.User;
		}
		return null;
	}
}

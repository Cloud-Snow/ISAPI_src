using System;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.UserProfiles;

internal class SiteSynchronizer
{
	internal static bool IsQuotaExceededException(Exception ex)
	{
		if (!(ex is SPException ex2))
		{
			return false;
		}
		if (ex2.ErrorCode != -2130575282)
		{
			return ex2.ErrorCode == -2130575247;
		}
		return true;
	}
}

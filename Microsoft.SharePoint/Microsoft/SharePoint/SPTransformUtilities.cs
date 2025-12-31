using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text.RegularExpressions;
using Microsoft.HtmlTrans;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

[Obsolete("This class is obsolete.", false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class SPTransformUtilities
{
	/// <param name="userAgent"></param>
	[Obsolete("This member is obsolete.", false)]
	public static BrowserType GetBrowserType(string userAgent)
	{
		switch (Regex.Match(userAgent, "^\\s*([\\w\\/\\s]+)").ToString())
		{
		case "Mozilla/4":
			return BrowserType.BT_IE4;
		case "Mozilla/1":
		case "Mozilla/2":
		case "Mozilla/3":
			return BrowserType.BT_IE3;
		default:
			return BrowserType.BT_IE4;
		}
	}

	/// <param name="userAgent"></param>
	[Obsolete("This member is obsolete.", false)]
	public static SPTransformCacheType GetCacheType(string userAgent)
	{
		SPTransformCacheType result = SPTransformCacheType.IE3;
		switch (GetBrowserType(userAgent))
		{
		case BrowserType.BT_IE3:
			result = SPTransformCacheType.IE3;
			break;
		case BrowserType.BT_IE4:
			result = SPTransformCacheType.IE4;
			break;
		case BrowserType.BT_UNKNOWN:
			throw new Exception("Unknown cache type");
		}
		return result;
	}

	/// <param name="originalFile"></param>
	/// <param name="bt"></param>
	[Obsolete("This member is obsolete.", false)]
	public static string GenerateTaskName(string originalFile, BrowserType bt)
	{
		int num = (int)bt;
		return originalFile + num.ToString(NumberFormatInfo.InvariantInfo) + "htmltrans";
	}

	/// <param name="originalFile"></param>
	public static string GenerateTaskName(string originalFile)
	{
		return originalFile + "doctrans";
	}
}

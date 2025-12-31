using System;
using System.Diagnostics;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Diagnostics;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PortalLog
{
	private PortalLog()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="ex">..</param>
	[Conditional("DEBUG")]
	public static void LaunchWatson(Exception ex)
	{
		ULS.SendExceptionTag(942765680u, ULSCat.msoulscat_OSRV_General, ex);
	}

	[Conditional("DEBUG")]
	internal static void LaunchWatsonTag(uint tagID, ULSCat categoryID, Exception ex)
	{
		ULS.SendExceptionTag(tagID, categoryID, ex);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="ex">..</param>
	public static void ShipLaunchWatson(Exception ex)
	{
		ULS.SendExceptionTag(942765681u, ULSCat.msoulscat_OSRV_General, ex);
	}

	internal static void ShipLaunchWatsonTag(uint tagID, ULSCat categoryID, Exception ex)
	{
		ULS.SendExceptionTag(tagID, categoryID, ex);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="ex">..</param>
	/// <param name="strExceptionContextInformationToLog">..</param>
	public static void ShipLaunchWatson(Exception ex, string strExceptionContextInformationToLog)
	{
		ULS.SendExceptionTag(942765682u, ULSCat.msoulscat_OSRV_General, ex, "{0}", strExceptionContextInformationToLog);
	}

	internal static void ShipLaunchWatsonTag(uint tagID, ULSCat categoryID, Exception ex, string strExceptionContextInformationToLog)
	{
		ULS.SendExceptionTag(tagID, categoryID, ex, "{0}", strExceptionContextInformationToLog);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="Level">..</param>
	/// <param name="format">..</param>
	/// <param name="Data">..</param>
	[Conditional("DEBUG")]
	public static void DebugLogString(PortalLogLevel Level, string format, params object[] Data)
	{
		if (ShouldLog(Level) && format != null)
		{
			string text = string.Format(CultureInfo.InvariantCulture, format, Data);
			ULS.SendTraceTag(942765683u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "{0}", text);
		}
	}

	[Conditional("DEBUG")]
	internal static void DebugLogStringTag(uint tagID, ULSCat categoryID, PortalLogLevel level, string format, params object[] args)
	{
		if (ShouldLog(level) && format != null)
		{
			string text = string.Format(CultureInfo.InvariantCulture, format, args);
			ULS.SendTraceTag(tagID, categoryID, ULSTraceLevel.Verbose, "{0}", text);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="Level">..</param>
	public static bool ShouldLog(PortalLogLevel Level)
	{
		return ULS.ShouldTrace(ULSCat.msoulscat_Unknown, (ULSTraceLevel)Level);
	}

	internal static bool ShouldLog(PortalLogLevel level, ULSCat categoryID)
	{
		return ULS.ShouldTrace(categoryID, (ULSTraceLevel)level);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="format">..</param>
	/// <param name="args">..</param>
	public static void LogString(string format, params object[] args)
	{
		try
		{
			if (format != null)
			{
				string text = ((args == null) ? format : string.Format(CultureInfo.InvariantCulture, format, args));
				ULS.SendTraceTag(942765684u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "{0}", text);
			}
		}
		catch
		{
		}
	}

	internal static void LogStringTag(uint tagID, ULSCat categoryID, string format, params object[] args)
	{
		try
		{
			if (format != null)
			{
				string text = ((args == null) ? format : string.Format(CultureInfo.InvariantCulture, format, args));
				ULS.SendTraceTag(tagID, categoryID, ULSTraceLevel.High, "{0}", text);
			}
		}
		catch
		{
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="s">..</param>
	public static void EnterFunction(string s)
	{
		string text = "Entering: ";
		ULS.SendTraceTag(942765685u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "{0}", text + s);
	}

	internal static void EnterFunctionTag(uint tagID, ULSCat categoryID, string s)
	{
		string text = "Entering: ";
		ULS.SendTraceTag(tagID, categoryID, ULSTraceLevel.Verbose, "{0}", text + s);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="s">..</param>
	public static void LeaveFunction(string s)
	{
		string text = "Leaving: ";
		ULS.SendTraceTag(942765686u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "{0}", text + s);
	}

	internal static void LeaveFunctionTag(uint tagID, ULSCat categoryID, string s)
	{
		string text = "Leaving: ";
		ULS.SendTraceTag(tagID, categoryID, ULSTraceLevel.Verbose, "{0}", text + s);
	}
}

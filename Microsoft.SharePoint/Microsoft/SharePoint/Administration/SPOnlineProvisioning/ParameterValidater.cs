using System;
using System.Globalization;
using System.Threading;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

public static class ParameterValidater
{
	public static void ValidateNotNull(string name, object value)
	{
		if (value == null)
		{
			ArgumentNullException ex = new ArgumentNullException(name);
			ULS.SendTraceTag(6154140u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "ParameterValidater: ArgumentNullException for [{0}] parameter", name);
			throw ex;
		}
	}

	public static void ValidateString(string name, string value)
	{
		ValidateNotNull(name, value);
		if (value.Trim().Length == 0)
		{
			ArgumentException ex = new ArgumentException(name);
			ULS.SendTraceTag(6154141u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "ParameterValidater: ArgumentException (string is empty) for [{0}] parameter", name);
			throw ex;
		}
	}

	public static void CheckUrlSchema(Uri uri)
	{
		if (uri == null)
		{
			throw new ArgumentNullException("uri");
		}
		if (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps)
		{
			ArgumentException ex = new ArgumentException("uri");
			ULS.SendTraceTag(6154142u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "ParameterValidater: SpoWebSecurityException (wrong Uri) - [{0}]", uri.ToString());
			throw ex;
		}
	}

	public static void ValidateUri(string siteAddress)
	{
		ValidateString("siteAddress", siteAddress);
		Uri uri;
		try
		{
			uri = new Uri(siteAddress);
		}
		catch (UriFormatException ex)
		{
			ULS.SendTraceTag(6154143u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "ParameterValidater: UriFormatException (invalid Uri) for siteAddress [{0}] - [{1}]", siteAddress, ex.Message);
			throw;
		}
		CheckUrlSchema(uri);
	}

	public static void ValidateGuidAgainstEmpty(string name, Guid value)
	{
		if (value == Guid.Empty)
		{
			ArgumentException ex = new ArgumentException("The Guid argument is empty.", name);
			ULS.SendTraceTag(6154144u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "ParameterValidater: Empty Guid [{0}]", name);
			throw ex;
		}
	}

	public static void ValidateIntegerAgainstNegative(string name, long value)
	{
		if (value < 0)
		{
			ArgumentException ex = new ArgumentException("Integer value cannot be negative.", name);
			ULS.SendTraceTag(6154145u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "ParameterValidater: Unexpected negative integer value [{0}] for parameter [{1}]", value, name);
			throw ex;
		}
	}

	public static void ValidateDoubleAgainstNegative(string name, double value)
	{
		if (value < 0.0)
		{
			ArgumentException ex = new ArgumentException("Integer value cannot be negative.", (name == null) ? string.Empty : name);
			ULS.SendTraceTag(6154146u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "ParameterValidater: Unexpected negative double value [{0}] for parameter [{1}]", value, name);
			throw ex;
		}
	}

	public static void ValidateEnumValueDefined(Type type, string name, object value)
	{
		if (!Enum.IsDefined(type, value))
		{
			ArgumentException ex = new ArgumentException("The enum argument is not defined.", name);
			ULS.SendTraceTag(6154147u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "ParameterValidater: The enum argument [{0}] is not defined.", name);
			throw ex;
		}
	}

	public static bool ParseBoolean(string value)
	{
		ValidateString("value", value);
		try
		{
			return bool.Parse(value);
		}
		catch (FormatException innerException)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "ParameterValidater: Invalid bool value - {0}", new object[1] { value });
			ApplicationException ex = new ApplicationException(text, innerException);
			ULS.SendTraceTag(6154176u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text);
			throw ex;
		}
	}

	public static int ParseInt32(string value)
	{
		ValidateString("value", value);
		try
		{
			return int.Parse(value, Thread.CurrentThread.CurrentUICulture);
		}
		catch (FormatException innerException)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "ParameterValidater: Invalid long value - {0}", new object[1] { value });
			ApplicationException ex = new ApplicationException(text, innerException);
			ULS.SendTraceTag(6154177u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text);
			throw ex;
		}
		catch (OverflowException innerException2)
		{
			string text2 = string.Format(CultureInfo.InvariantCulture, "ParameterValidater: Long value overflow - {0}", new object[1] { value });
			ApplicationException ex2 = new ApplicationException(text2, innerException2);
			ULS.SendTraceTag(6154178u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text2);
			throw ex2;
		}
	}

	public static long ParseInt64(string value)
	{
		ValidateString("value", value);
		try
		{
			return long.Parse(value, Thread.CurrentThread.CurrentUICulture);
		}
		catch (FormatException innerException)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "ParameterValidater: Invalid long value - {0}", new object[1] { value });
			ApplicationException ex = new ApplicationException(text, innerException);
			ULS.SendTraceTag(6154179u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text);
			throw ex;
		}
		catch (OverflowException innerException2)
		{
			string text2 = string.Format(CultureInfo.InvariantCulture, "ParameterValidater: Long value overflow - {0}", new object[1] { value });
			ApplicationException ex2 = new ApplicationException(text2, innerException2);
			ULS.SendTraceTag(6154180u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text2);
			throw ex2;
		}
	}

	public static double ParseDouble(string value)
	{
		ValidateString("value", value);
		try
		{
			return double.Parse(value, Thread.CurrentThread.CurrentUICulture);
		}
		catch (FormatException innerException)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "ParameterValidater: Invalid double value - {0}", new object[1] { value });
			ApplicationException ex = new ApplicationException(text, innerException);
			ULS.SendTraceTag(6154181u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text);
			throw ex;
		}
		catch (OverflowException innerException2)
		{
			string text2 = string.Format(CultureInfo.InvariantCulture, "ParameterValidater: Double value overflow - {0}", new object[1] { value });
			ApplicationException ex2 = new ApplicationException(text2, innerException2);
			ULS.SendTraceTag(6154182u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text2);
			throw ex2;
		}
	}
}

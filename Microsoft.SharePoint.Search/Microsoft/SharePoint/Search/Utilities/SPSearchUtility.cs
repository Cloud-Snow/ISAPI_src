using System;
using System.Data.SqlClient;

namespace Microsoft.SharePoint.Search.Utilities;

internal class SPSearchUtility
{
	public const string CommaSeperator = ",";

	public const string BoundVariableFieldItemFormatString = "<{{{0}}}=<{1}>>";

	public const string ActionQueriesFieldItemFormatString = "<<{0}>:<{1}>>";

	public static readonly Version O14ContractVersion = new Version("14.0.0.0");

	public static readonly Version O14Point5ContractVersion = new Version("14.5.0.0");

	public static readonly Version O15ContractVersion = new Version("15.0.0.0");

	public static string EncodeQueryRuleEvaluationFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return value;
		}
		return value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");
	}

	public static string DecodeQueryRuleEvaluationFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return value;
		}
		return value.Replace(">", "&gt;").Replace("<", "&lt;").Replace("&", "&amp;");
	}

	public static bool IsVersionO14(Version version)
	{
		if (!(version == null))
		{
			return version.Equals(O14ContractVersion);
		}
		return true;
	}

	public static bool IsVersionO15(Version version)
	{
		if (version != null)
		{
			return version.Equals(O15ContractVersion);
		}
		return false;
	}

	public static bool IsVersionO14point5(Version version)
	{
		if (version != null)
		{
			return version.Equals(O14Point5ContractVersion);
		}
		return false;
	}

	public static DateTime ReadUtcTimeFromDb(SqlDataReader reader, int columnOrdinal)
	{
		return new DateTime(reader.GetDateTime(columnOrdinal).Ticks, DateTimeKind.Utc);
	}
}

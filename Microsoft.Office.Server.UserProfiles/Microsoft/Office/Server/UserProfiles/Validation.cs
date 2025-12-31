using System;
using System.Globalization;
using Microsoft.Office.Server.Internal.Resources;

namespace Microsoft.Office.Server.UserProfiles;

internal class Validation
{
	public static string SqlStringValidate(string StringName, string StringValue, int MaxLength, bool fTrimRequired, bool fAllowEmpty, bool fIsURI)
	{
		if (StringValue == null)
		{
			if (!fAllowEmpty)
			{
				throw new InvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Helpers_cs0"), new object[1] { StringName }));
			}
		}
		else
		{
			if (fTrimRequired)
			{
				StringValue = StringValue.Trim();
			}
			if (!fAllowEmpty && StringValue.Length == 0)
			{
				throw new InvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Helpers_cs0"), new object[1] { StringName }));
			}
			if (StringValue.Length > MaxLength)
			{
				throw new InvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Helpers_cs1"), new object[2] { StringName, MaxLength }));
			}
			if (fIsURI && !Uri.CheckSchemeName(StringValue))
			{
				throw new InvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Helpers_SqlStringValidate_BadURISchemaName"), new object[2] { StringName, StringValue }));
			}
		}
		return StringValue;
	}
}

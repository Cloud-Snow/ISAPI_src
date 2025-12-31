using System;
using Microsoft.Office.Server.Search;

namespace Microsoft.Search.Administration.CommandLine;

internal class BooleanValidator : Microsoft.Search.Administration.CommandLine.ParameterValidator
{
	internal override string Validate(Microsoft.Search.Administration.CommandLine.Field[] fields)
	{
		string text = base.Validate(fields);
		if (text == null)
		{
			string result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidBooleanErrorText);
			if (fields[0].Value == null)
			{
				return result;
			}
			string value = fields[0].Value;
			try
			{
				bool.Parse(value);
			}
			catch (FormatException)
			{
				return result;
			}
		}
		return text;
	}
}

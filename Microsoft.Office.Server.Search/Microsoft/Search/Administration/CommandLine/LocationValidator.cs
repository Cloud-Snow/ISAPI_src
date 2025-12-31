using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class LocationValidator : Microsoft.Search.Administration.CommandLine.RegexValidator
{
	internal LocationValidator()
		: base("^[a-zA-Z]:(\\\\[a-zA-Z0-9-._ ]+)+\\\\?$", Microsoft.Search.Administration.CommandLine.RegexValidationType.Legal)
	{
	}

	internal override string Validate(Microsoft.Search.Administration.CommandLine.Field[] fields)
	{
		string text = base.Validate(fields);
		if (text == null)
		{
			string value = fields[0].Value;
			value = value.Trim();
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ValidateApplicationPath(value, int.Parse("60000000"));
		}
		return text;
	}
}

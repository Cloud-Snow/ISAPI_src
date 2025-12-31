using Microsoft.Office.Server.Search;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class ExistingSearchAppValidator : Microsoft.Search.Administration.CommandLine.ParameterValidator
{
	internal override string Validate(Microsoft.Search.Administration.CommandLine.Field[] fields)
	{
		string text = base.Validate(fields);
		if (text == null && SearchServiceApplication.GetApplicationByName(fields[0].Value) == null)
		{
			text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidSearchAppName);
		}
		return text;
	}
}

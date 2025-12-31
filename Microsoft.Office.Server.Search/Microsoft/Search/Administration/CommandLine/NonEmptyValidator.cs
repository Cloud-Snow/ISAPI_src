using Microsoft.Office.Server.Search;

namespace Microsoft.Search.Administration.CommandLine;

internal class NonEmptyValidator : Microsoft.Search.Administration.CommandLine.ParameterValidator
{
	internal NonEmptyValidator()
	{
	}

	internal NonEmptyValidator(int numberOfFields)
	{
		m_numberOfFields = numberOfFields;
	}

	internal override string Validate(Microsoft.Search.Administration.CommandLine.Field[] fields)
	{
		string text = base.Validate(fields);
		if (text == null)
		{
			foreach (Microsoft.Search.Administration.CommandLine.Field field in fields)
			{
				string value = field.Value;
				if (value != null && value.Trim().Length == 0)
				{
					text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.MissingValueErrorText);
					break;
				}
			}
		}
		return text;
	}
}

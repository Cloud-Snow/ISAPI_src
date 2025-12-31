using System.Globalization;
using System.Text.RegularExpressions;
using Microsoft.Office.Server.Search;

namespace Microsoft.Search.Administration.CommandLine;

internal class RegexValidator : Microsoft.Search.Administration.CommandLine.NonEmptyValidator
{
	private string m_strRegex;

	private Microsoft.Search.Administration.CommandLine.RegexValidationType m_validationType;

	internal RegexValidator(string strRegex, Microsoft.Search.Administration.CommandLine.RegexValidationType validationType)
	{
		m_strRegex = strRegex;
		m_validationType = validationType;
	}

	internal RegexValidator(string strRegex)
		: this(strRegex, Microsoft.Search.Administration.CommandLine.RegexValidationType.Legal)
	{
	}

	internal override string Validate(Microsoft.Search.Administration.CommandLine.Field[] fields)
	{
		string text = base.Validate(fields);
		if (text == null)
		{
			string value = fields[0].Value;
			Regex regex = new Regex(m_strRegex, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
			bool success = regex.Match(value).Success;
			if ((m_validationType == Microsoft.Search.Administration.CommandLine.RegexValidationType.Legal && !success) || (m_validationType == Microsoft.Search.Administration.CommandLine.RegexValidationType.Illegal && success))
			{
				text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidValueErrorText), new object[1] { value });
			}
		}
		return text;
	}
}

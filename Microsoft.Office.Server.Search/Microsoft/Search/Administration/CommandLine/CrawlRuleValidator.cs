using System;
using System.Globalization;
using Microsoft.Office.Server.Search;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class CrawlRuleValidator : Microsoft.Search.Administration.CommandLine.NonEmptyValidator
{
	private SearchServiceApplication searchApp;

	internal CrawlRuleValidator()
		: base(1)
	{
	}

	internal void SetSearchApplication(SearchServiceApplication searchApp)
	{
		this.searchApp = searchApp;
	}

	internal override string Validate(Microsoft.Search.Administration.CommandLine.Field[] fields)
	{
		if (searchApp == null)
		{
			throw new InvalidProgramException();
		}
		string text = base.Validate(fields);
		if (text == null)
		{
			bool flag = false;
			Content content = new Content(searchApp);
			foreach (CrawlRule crawlRule in content.CrawlRules)
			{
				if (crawlRule.Path.Equals(fields[0].Value))
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidValueErrorText), new object[1] { fields[0].Value });
			}
		}
		return text;
	}
}

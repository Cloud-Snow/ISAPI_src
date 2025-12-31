using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class CrawlRuleParameter : Microsoft.Search.Administration.CommandLine.Parameter
{
	internal CrawlRuleParameter()
		: base("rulepath", new Microsoft.Search.Administration.CommandLine.Field(null, required: true), new Microsoft.Search.Administration.CommandLine.CrawlRuleValidator())
	{
	}

	internal void SetSearchApplication(SearchServiceApplication searchApp)
	{
		((Microsoft.Search.Administration.CommandLine.CrawlRuleValidator)base.Validator).SetSearchApplication(searchApp);
	}
}

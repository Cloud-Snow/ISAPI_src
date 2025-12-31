using System;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class PerformanceLevelParameter : Microsoft.Search.Administration.CommandLine.Parameter
{
	internal SearchPerformanceLevel PerformanceLevel => (SearchPerformanceLevel)Enum.Parse(typeof(SearchPerformanceLevel), GetValue(), ignoreCase: true);

	internal PerformanceLevelParameter()
		: base("farmperformancelevel", new Microsoft.Search.Administration.CommandLine.Field(null, required: false), new Microsoft.Search.Administration.CommandLine.RegexValidator("^reduced$|^partlyreduced$|^maximum$"))
	{
	}
}

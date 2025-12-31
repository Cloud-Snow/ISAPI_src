namespace Microsoft.Search.Administration.CommandLine;

internal class RoleParameter : Microsoft.Search.Administration.CommandLine.Parameter
{
	internal RoleParameter(Microsoft.Search.Administration.CommandLine.ActionParameter dependentParameter)
		: base("role", new Microsoft.Search.Administration.CommandLine.Field(null, required: false), new Microsoft.Search.Administration.CommandLine.RegexValidator("^index$|^query$|^indexquery$"))
	{
	}
}

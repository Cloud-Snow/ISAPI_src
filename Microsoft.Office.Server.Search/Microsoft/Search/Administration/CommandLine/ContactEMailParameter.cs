using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class ContactEMailParameter : Microsoft.Search.Administration.CommandLine.Parameter
{
	private Microsoft.Search.Administration.CommandLine.ActionParameter dependentParameter;

	internal override bool IsMissing
	{
		get
		{
			SearchServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SearchServiceInstance>();
			if ((value != null && value.Service != null && !string.IsNullOrEmpty((value.Service.Clone() as SearchService).ContactEmail)) || (dependentParameter != null && (dependentParameter.Action != Microsoft.Search.Administration.CommandLine.Action.Start || !dependentParameter.IsSpecified)))
			{
				m_Fields[0].Required = false;
			}
			return base.IsMissing;
		}
	}

	internal ContactEMailParameter(Microsoft.Search.Administration.CommandLine.ActionParameter dependentParameter)
		: base("farmcontactemail", new Microsoft.Search.Administration.CommandLine.Field(null, required: true), new Microsoft.Search.Administration.CommandLine.RegexValidator("^[^ \\r\\t\\n\\f@]+@[^ \\r\\t\\n\\f@]+$"))
	{
		this.dependentParameter = dependentParameter;
	}
}

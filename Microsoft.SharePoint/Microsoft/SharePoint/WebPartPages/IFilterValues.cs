using System.Collections.ObjectModel;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Interface for parameters that describe the interaction between the data provider and the consumer of provider data.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IFilterValues
{
	/// <summary>Gets a string that represents the parameter name. This is typically the same name as the consumer parameter that was selected by the end user during the filter <see cref="T:Microsoft.SharePoint.WebPartPages.WebPart" /> connection configuration.</summary>
	/// <returns>The string that represents the name of the parameter being passed between the consumer and the provider.</returns>
	string ParameterName { get; }

	/// <summary>Gets the actual parameter values from the filter provider that will be used by the filter consumer.</summary>
	/// <returns>The collection of values that is sent by the provider.</returns>
	ReadOnlyCollection<string> ParameterValues { get; }

	/// <summary>Called by a filter consumer to indicate what parameters it supports.</summary>
	/// <param name="parameters">A read-only collection of consumer <see cref="T:Microsoft.SharePoint.WebPartPages.ConsumerParameter" /> objects.</param>
	void SetConsumerParameters(ReadOnlyCollection<ConsumerParameter> parameters);
}

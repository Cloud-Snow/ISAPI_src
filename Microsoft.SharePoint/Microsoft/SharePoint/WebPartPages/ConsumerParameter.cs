using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Gets values from the <see cref="T:Microsoft.SharePoint.WebPartPages.ConsumerParameterCapabilities" /> enumeration.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ConsumerParameter
{
	private string name;

	private ConsumerParameterCapabilities capabilities;

	/// <summary>Gets the name string.</summary>
	public string Name => name;

	/// <summary>Gets the types of values the filter consumer expects to receive.</summary>
	public ConsumerParameterCapabilities Capabilities => capabilities;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.ConsumerParameter" /> class.</summary>
	/// <param name="name"></param>
	/// <param name="capabilities"></param>
	public ConsumerParameter(string name, ConsumerParameterCapabilities capabilities)
	{
		this.name = name;
		this.capabilities = capabilities;
	}
}

using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents an inheritable property of a string value.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class InheritableStringProperty : InheritableProperty<string>
{
	private InheritableStringProperty()
	{
	}

	internal InheritableStringProperty(PublishingWeb area)
		: base(area)
	{
	}
}

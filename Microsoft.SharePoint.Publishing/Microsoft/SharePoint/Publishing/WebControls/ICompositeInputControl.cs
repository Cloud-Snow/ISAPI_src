using System.Security.Permissions;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>An interface that can be implemented by composite controls. Used to create external controls that will allow easy access to the main input control of the child controls.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ICompositeInputControl
{
	/// <summary>Returns the main input control of the composite controls child controls.</summary>
	Control PrimaryInputControl { get; }
}

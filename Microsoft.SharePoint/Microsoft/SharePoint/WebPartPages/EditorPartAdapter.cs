using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls.WebParts;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>This class and its members are reserved for internal use and are not intended to be used directly from your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public abstract class EditorPartAdapter : EditorPart
{
	/// <summary>For internal use only. </summary>
	public sealed override bool ApplyChanges()
	{
		return ApplyChangesInternal();
	}

	/// <summary>For internal use only. </summary>
	protected abstract bool ApplyChangesInternal();

	protected EditorPartAdapter()
	{
	}
}

using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IDesignerEventAccessor
{
	/// <param name="e"></param>
	void OnDesignerLoad(EventArgs e);

	/// <param name="e"></param>
	void OnDesignerPreRender(EventArgs e);
}

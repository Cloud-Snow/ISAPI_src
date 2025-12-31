using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IFormDelegateControlSource
{
	/// <param name="objOfInterest"></param>
	void OnFormInit(object objOfInterest);

	/// <param name="objOfInterest"></param>
	void OnFormSave(object objOfInterest);
}

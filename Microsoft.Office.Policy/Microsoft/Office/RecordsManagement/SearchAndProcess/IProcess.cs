using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.SearchAndProcess;

/// <summary>The interface that must be implemented by an assembly to process items as part of a search and process operation.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IProcess
{
	/// <summary>Performs custom processing on the specified item.</summary>
	/// <returns>A Boolean that specifies whether the item was successfully processed.</returns>
	/// <param name="item">The item to be processed.</param>
	/// <param name="rgstrOtherArgs">Any optional arguments the user specified for Office SharePoint Server 2007 to pass to the assembly.</param>
	/// <param name="strMessage">An output parameter for the assembly to return detailed processing information to Office SharePoint Server 2007.</param>
	bool ProcessItem(SPListItem item, string[] rgstrOtherArgs, out string strMessage);
}

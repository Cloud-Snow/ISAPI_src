using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Formats, for use in a UI, a tree presentation of the components on the farm that can be backed up. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IBackupRestoreTreeFormatter
{
	/// <summary>Formats a string that will mark the beginning of a list of child nodes. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the beginning of a list of peer nodes that are each immediate children of <paramref name="obj" />. </returns>
	/// <param name="obj">The component for the current node.</param>
	/// <param name="depth">The depth in the tree of the current node.</param>
	string PreChildren(SPBackupRestoreObject obj, int depth);

	/// <summary>Formats a string that will mark the end of a list of child nodes. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the end of a list of peer nodes that are each immediate children of <paramref name="obj" />. </returns>
	/// <param name="obj">The component for the current node.</param>
	/// <param name="depth">The depth in the tree of the current node.</param>
	string PostChildren(SPBackupRestoreObject obj, int depth);

	/// <summary>Formats a string that will appear before the name of the component at the current node. </summary>
	/// <returns>A <see cref="T:System.String" /> that will appear in the tree before each component name. </returns>
	/// <param name="obj">The component for the current node.</param>
	/// <param name="depth">The depth in the tree of the current node.</param>
	string PreObject(SPBackupRestoreObject obj, int depth);

	/// <summary>Formats the name of the component (such as farm, Web service, Web application, or content database) at the current node of the tree. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name, possibly formatted and annotated, of the Windows SharePoint Services content component for the current node.   </returns>
	/// <param name="obj">The component for the current node.</param>
	/// <param name="depth">The depth in the tree of the current node.</param>
	string Object(SPBackupRestoreObject obj, int depth);

	/// <summary>Formats a string that will appear after the name of the component at the current node. </summary>
	/// <returns>A <see cref="T:System.String" /> that will appear in the tree after each component name. </returns>
	/// <param name="obj">The component for the current node.</param>
	/// <param name="depth">The depth in the tree of the current node.</param>
	string PostObject(SPBackupRestoreObject obj, int depth);
}

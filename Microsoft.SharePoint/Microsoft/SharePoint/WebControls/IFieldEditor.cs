using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>When implemented by a class that inherits from the <see cref="T:System.Web.UI.UserControl" />, class, this class assists in the rendering of a field property editor control on a new column creation page or a column edit page, which in Windows SharePoint Services 3.0 are the New Site Column, Change Site Column, Create Column, and Change Column pages.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IFieldEditor
{
	/// <summary>Gets a value that indicates whether the field property editor should be in a special section on the page. </summary>
	/// <returns>true if the editor should be in its own section; otherwise, false. </returns>
	bool DisplayAsNewSection { get; }

	/// <summary>Initializes the field property editor when the page loads.</summary>
	/// <param name="field">An object that instantiates a custom field (column) class that derives from the <see cref="T:Microsoft.SharePoint.SPField" /> class. </param>
	void InitializeWithField(SPField field);

	/// <summary>Validates and saves the changes the user has made in the field property editor control. </summary>
	/// <param name="field">The field (column) whose properties are being saved.</param>
	/// <param name="isNewField">true to indicate that the field is being created; false to indicate that an existing field is being modified.</param>
	void OnSaveChange(SPField field, bool isNewField);
}

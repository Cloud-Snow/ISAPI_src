using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class KeyFiltersFormIterator : ListFieldIterator
{
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	protected override string DefaultTemplateName => "KeyFiltersFormIterator";

	protected override void CreateChildControls()
	{
		Controls.Clear();
		foreach (SPField field in base.Fields)
		{
			if (!field.Hidden)
			{
				KeyFilterCompositeField keyFilterCompositeField = new KeyFilterCompositeField();
				if (KeyFiltersControl.MatchesCurrentTreeField(field.InternalName))
				{
					keyFilterCompositeField.ControlMode = SPControlMode.Display;
					keyFilterCompositeField.Visible = false;
				}
				else
				{
					keyFilterCompositeField.ControlMode = base.ControlMode;
					keyFilterCompositeField.Visible = true;
				}
				keyFilterCompositeField.FieldName = field.InternalName;
				Controls.Add(keyFilterCompositeField);
			}
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.Server.WebControls.KeyFiltersFormIterator" /> object.</summary>
	public KeyFiltersFormIterator()
	{
	}
}

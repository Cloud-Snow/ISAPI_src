using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.WebControls.FieldTypes;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SPFieldTargetToControl : BaseFieldControl, INamingContainer
{
	private AudienceEditor audienceEditor;

	private AudienceEditor.AudienceType audienceTypes = AudienceEditor.AudienceType.GlobalAudience | AudienceEditor.AudienceType.DL | AudienceEditor.AudienceType.SharePointGroup;

	private bool required;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override object Value
	{
		get
		{
			EnsureChildControls();
			audienceEditor.Validate();
			return audienceEditor.Text;
		}
		set
		{
			EnsureChildControls();
			audienceEditor.Text = (string)value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public AudienceEditor.AudienceType AudienceTypes
	{
		get
		{
			return audienceTypes;
		}
		set
		{
			audienceTypes = value;
		}
	}

	public bool Required
	{
		get
		{
			return required;
		}
		set
		{
			required = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		audienceEditor = new AudienceEditor();
		audienceEditor.Types = audienceTypes;
		audienceEditor.Visible = SPControlMode.Display != base.ControlMode;
		audienceEditor.Width = Unit.Pixel(386);
		audienceEditor.AllowEmpty = !required;
		Controls.Add(audienceEditor);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="output"></param>
	protected override void RenderFieldForDisplay(HtmlTextWriter output)
	{
		if (ItemFieldValue == null || ((string)ItemFieldValue).Trim().Length == 0)
		{
			output.Write(SPHttpUtility.HtmlEncode(StringResourceManager.GetString("AudienceTargetToField_NoTargeted")));
			return;
		}
		Value = (string)ItemFieldValue;
		audienceEditor.Validate();
		foreach (PickerEntity entity in audienceEditor.Entities)
		{
			output.Write(SPHttpUtility.HtmlEncode(entity.DisplayText));
			output.Write("<br>");
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SPFieldTargetToControl()
	{
	}
}

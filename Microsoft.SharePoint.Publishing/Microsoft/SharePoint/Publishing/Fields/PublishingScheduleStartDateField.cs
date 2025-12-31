using System.Security.Permissions;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>Represents a field containing publishing schedule start dates.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingScheduleStartDateField : PublishingScheduleFieldBase
{
	/// <summary>Returns a <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object for editing the value objects for this field.</summary>
	/// <returns>An object of type <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" />.</returns>
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			PublishingScheduleFieldControl publishingScheduleFieldControl = new PublishingScheduleFieldControl();
			publishingScheduleFieldControl.FieldName = base.InternalName;
			if (SPContext.Current.FormContext.FormMode != SPControlMode.Invalid)
			{
				publishingScheduleFieldControl.PublishingScheduleControl.UseAsEndDate = false;
			}
			return publishingScheduleFieldControl;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.PublishingScheduleStartDateField" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly constructed <see cref="T:Microsoft.SharePoint.Publishing.Fields.PublishingScheduleStartDateField" /> object.</param>
	/// <param name="fieldName">Name of the new field to add.</param>
	public PublishingScheduleStartDateField(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.PublishingScheduleStartDateField" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly constructed <see cref="T:Microsoft.SharePoint.Publishing.Fields.PublishingScheduleStartDateField" /> object.</param>
	/// <param name="typeName">Name of the type of new field to add.</param>
	/// <param name="displayName">Display name for the new field.</param>
	public PublishingScheduleStartDateField(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}
}

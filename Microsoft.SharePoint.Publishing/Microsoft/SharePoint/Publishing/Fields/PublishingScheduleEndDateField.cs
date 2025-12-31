using System.Security.Permissions;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>Represents a field that contains a publishing schedule end date.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingScheduleEndDateField : PublishingScheduleFieldBase
{
	/// <summary>Returns the <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object for displaying editing field values.</summary>
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			PublishingScheduleFieldControl publishingScheduleFieldControl = new PublishingScheduleFieldControl();
			publishingScheduleFieldControl.FieldName = base.InternalName;
			if (SPContext.Current.FormContext.FormMode != SPControlMode.Invalid)
			{
				publishingScheduleFieldControl.PublishingScheduleControl.UseAsEndDate = true;
			}
			return publishingScheduleFieldControl;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.PublishingScheduleEndDateField" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly constructed <see cref="T:Microsoft.SharePoint.Publishing.Fields.PublishingScheduleEndDateField" />  object.</param>
	/// <param name="fieldName">Name of the new field to add.</param>
	public PublishingScheduleEndDateField(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.PublishingScheduleEndDateField" /> class.</summary>
	/// <param name="fields">Collection of fields into which to add the newly constructed <see cref="T:Microsoft.SharePoint.Publishing.Fields.PublishingScheduleEndDateField" /> object.</param>
	/// <param name="typeName">Name of the type of new field to add.</param>
	/// <param name="displayName">Display name for the new field.</param>
	public PublishingScheduleEndDateField(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}
}

using System;
using System.Drawing;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents the control used to edit the ScheduledItem.StartDate or ScheduledItem.EndDate of a ScheduledItem.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ToolboxBitmap(typeof(Calendar))]
public sealed class PublishingScheduleFieldControl : BaseFieldControl
{
	private PublishingScheduleControl scheduleControl;

	/// <summary>Get and sets the internal format (and data type) of the SPField value.</summary>
	public override object Value
	{
		get
		{
			EnsureChildControls();
			return scheduleControl.Value;
		}
		set
		{
			EnsureChildControls();
			scheduleControl.Value = (DateTime)value;
		}
	}

	internal PublishingScheduleControl PublishingScheduleControl
	{
		get
		{
			EnsureChildControls();
			return scheduleControl;
		}
	}

	/// <summary>Creates child controls of the parent <see cref="T:Microsoft.SharePoint.Publishing.WebControls.PublishingScheduleFieldControl" /> object.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (Field != null)
		{
			base.CreateChildControls();
			scheduleControl = new PublishingScheduleControl();
			if (Field is PublishingScheduleEndDateField)
			{
				scheduleControl.UseAsEndDate = true;
			}
			Controls.Add(scheduleControl);
		}
	}

	/// <summary>Renders a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.PublishingScheduleFieldControl" /> object for display based on output from the HTML text writer.</summary>
	/// <param name="output">The stream of markup characters and text from an HtmlTextWriter class.</param>
	protected override void RenderFieldForDisplay(HtmlTextWriter output)
	{
		bool flag = true;
		if (ItemFieldValue != null)
		{
			DateTime dateTime = (DateTime)ItemFieldValue;
			if (dateTime == ScheduledItem.ImmediateDate)
			{
				output.WriteEncodedText(Resources.GetString("DeployStatusNowTime"));
				flag = false;
			}
			else if (dateTime == ScheduledItem.NeverEndDate)
			{
				output.WriteEncodedText(Resources.GetString("DeployStatusNeverTime"));
				flag = false;
			}
		}
		if (flag)
		{
			base.RenderFieldForDisplay(output);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.PublishingScheduleFieldControl" /> object.</summary>
	public PublishingScheduleFieldControl()
	{
	}
}

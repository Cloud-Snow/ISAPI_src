using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders the value of a particular field (column) in a particular row, either as a simple label control or, depending on the field type and page type, as a UI element. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileListField : SPMobileBaseFieldControl
{
	private SPMobileBaseFieldControl m_FieldRenderingControl;

	internal SPMobileBaseFieldControl FieldRenderingControl
	{
		get
		{
			if (m_FieldRenderingControl == null && Field != null)
			{
				m_FieldRenderingControl = Field.FieldRenderingMobileControl;
			}
			return m_FieldRenderingControl;
		}
	}

	protected override void RegisterFieldControl()
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (Field != null)
		{
			Controls.Clear();
			if (FieldRenderingControl == null)
			{
				base.CreateChildControls();
				return;
			}
			FieldRenderingControl.BreakAfter = BreakAfter;
			FieldRenderingControl.EllipsisEnabled = EllipsisEnabled;
			Controls.Add(FieldRenderingControl);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileListField" /> class. </summary>
	public SPMobileListField()
	{
	}
}

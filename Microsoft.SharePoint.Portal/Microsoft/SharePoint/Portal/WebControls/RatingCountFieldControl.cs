using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class RatingCountFieldControl : BaseFieldControl
{
	public override object Value
	{
		get
		{
			EnsureChildControls();
			return ItemFieldValue;
		}
		set
		{
			EnsureChildControls();
			ItemFieldValue = value;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RenderControl(HtmlTextWriter output)
	{
		InternalRender(output);
	}

	private void InternalRender(HtmlTextWriter output)
	{
		if (output != null)
		{
			double num = ((ItemFieldValue != null) ? ((double)ItemFieldValue) : 0.0);
			string value = Convert.ToString(num, CultureInfo.CurrentCulture);
			output.Write(value);
		}
	}

	public RatingCountFieldControl()
	{
	}
}

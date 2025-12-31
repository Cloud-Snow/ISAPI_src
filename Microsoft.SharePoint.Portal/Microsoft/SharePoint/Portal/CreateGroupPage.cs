using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class CreateGroupPage : UnsecuredLayoutsPageBase
{
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		ScriptLink.RegisterOnDemand(this, Page, "autofill.js", localizable: false);
		ScriptLink.RegisterOnDemand(this, Page, "clientpeoplepicker.js", localizable: false);
		ScriptLink.Register(this, Page, "clienttemplates.js", localizable: false, defer: false);
		ScriptLink.Register(this, Page, "clientforms.js", localizable: false, defer: false);
		if (Context != null && SPContext.Current != null && SPContext.Current.Web != null && SPRequestParameterUtility.QueryStringEquals(Context.Request, "IsEdit", "1", StringComparison.InvariantCulture) && Page.Master.FindControl("PlaceHolderPageTitle") is ContentPlaceHolder contentPlaceHolder)
		{
			EncodedLiteral encodedLiteral = new EncodedLiteral();
			encodedLiteral.Text = SPUtility.GetLocalizedString("$Resources:spscore,GroupEditPropertiesDialogTitle", null, checked((uint)CultureInfo.CurrentUICulture.LCID));
			encodedLiteral.EncodeMethod = SPEncodeMethod.HtmlEncode;
			contentPlaceHolder.Controls.Clear();
			contentPlaceHolder.Controls.Add(encodedLiteral);
		}
	}
}

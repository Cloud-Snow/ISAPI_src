using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the InputFormRangeValidator.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class InputFormRangeValidator : RangeValidator
{
	/// <summary>Gets or sets the ErrorImangeUrl.</summary>
	public string ErrorImageUrl
	{
		get
		{
			string text = (string)ViewState["ErrorImageUrl"];
			if (text != null)
			{
				return text;
			}
			return "";
		}
		set
		{
			ViewState["ErrorImageUrl"] = value;
		}
	}

	/// <summary>Gets or sets the Boolean BreakBefore property.</summary>
	public bool BreakBefore
	{
		get
		{
			object obj = ViewState["BreakBefore"];
			if (obj == null)
			{
				return true;
			}
			return (bool)obj;
		}
		set
		{
			ViewState["BreakBefore"] = value;
		}
	}

	/// <summary>Gets or sets the Boolean BreakAfter property.</summary>
	public bool BreakAfter
	{
		get
		{
			object obj = ViewState["BreakAfter"];
			if (obj == null)
			{
				return false;
			}
			return (bool)obj;
		}
		set
		{
			ViewState["BreakAfter"] = value;
		}
	}

	public override string Text
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return WebControlUtility.GetValidatorText(ErrorImageUrl, (OriginalErrorMessage == null) ? base.ErrorMessage : OriginalErrorMessage, BreakBefore, BreakAfter);
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.Text = SPHttpUtility.HtmlEncode(value);
		}
	}

	internal string OriginalErrorMessage
	{
		get
		{
			return ViewState["OriginalErrorMessage"] as string;
		}
		set
		{
			ViewState["OriginalErrorMessage"] = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.InputFormRangeValidator" /> class.</summary>
	public InputFormRangeValidator()
	{
		InitializeWSSValidator.InitializeValidator(this);
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		base.Display = ValidatorDisplay.Dynamic;
		base.SetFocusOnError = true;
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Page.IsPostBack && !string.IsNullOrEmpty(OriginalErrorMessage))
		{
			base.ErrorMessage = SPHttpUtility.NoEncode(OriginalErrorMessage);
			OriginalErrorMessage = null;
		}
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		OriginalErrorMessage = base.ErrorMessage;
		base.ErrorMessage = SPHttpUtility.HtmlEncode(base.ErrorMessage);
		base.OnPreRender(e);
	}
}

using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Verifies whether a page layout already exists in the Master Page Gallery.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PageLayoutValidator : BaseValidator
{
	private PageLayoutCollection pageLayoutCollection;

	private SPFolder folder;

	private bool validIfExist = true;

	/// <summary>Gets or sets a value which indicates whether to check for the existence or absence of the page layout.</summary>
	/// <returns>true to check for existence; false to check for absence.</returns>
	[Bindable(true)]
	[Category("Behavior")]
	[DefaultValue("true")]
	public bool ValidIfExists
	{
		get
		{
			return validIfExist;
		}
		set
		{
			validIfExist = value;
		}
	}

	internal PageLayoutCollection PageLayoutCollection
	{
		get
		{
			return pageLayoutCollection;
		}
		set
		{
			pageLayoutCollection = value;
		}
	}

	internal SPFolder Folder
	{
		get
		{
			return folder;
		}
		set
		{
			folder = value;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override bool EvaluateIsValid()
	{
		string controlValidationValue = GetControlValidationValue(base.ControlToValidate);
		if (controlValidationValue == null)
		{
			return true;
		}
		bool flag = PageLayoutCollection.Contains(controlValidationValue, Folder);
		if (validIfExist)
		{
			return flag;
		}
		return !flag;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.PageLayoutValidator" /> object.</summary>
	public PageLayoutValidator()
	{
	}
}

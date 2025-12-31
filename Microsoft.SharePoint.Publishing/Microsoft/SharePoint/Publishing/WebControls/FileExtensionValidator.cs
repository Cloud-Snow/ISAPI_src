using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Validates that the value of an input field ends in the specified file name extension. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class FileExtensionValidator : BaseValidator
{
	private string fileExtension = string.Empty;

	private bool fireIfSecondary = true;

	/// <summary>Gets the file name extension to validate.</summary>
	public string FileExtension
	{
		get
		{
			return fileExtension;
		}
		set
		{
			fileExtension = value;
		}
	}

	/// <summary>Indicates whether the file name extension validator should be raised if other validators have already been raised.</summary>
	/// <returns>This property is useful if there are multiple validators (such as a required field validator) and you do not want more than one error message returned.</returns>
	public bool FireIfSecondary
	{
		get
		{
			return fireIfSecondary;
		}
		set
		{
			fireIfSecondary = value;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override bool EvaluateIsValid()
	{
		if (!FireIfSecondary && !Page.IsValid)
		{
			return true;
		}
		return GetControlValidationValue(base.ControlToValidate)?.EndsWith(FileExtension, StringComparison.OrdinalIgnoreCase) ?? true;
	}

	/// <summary>Initializes a new instance of the FileExtensionValidator object.</summary>
	public FileExtensionValidator()
	{
	}
}

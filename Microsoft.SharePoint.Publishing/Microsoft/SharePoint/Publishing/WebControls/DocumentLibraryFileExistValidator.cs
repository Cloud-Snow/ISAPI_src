using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Verifies whether a file exists in the document library.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class DocumentLibraryFileExistValidator : BaseValidator
{
	private SPDocumentLibrary documentLibrary;

	private string appendFileExtension = string.Empty;

	private string folderUrlPart = string.Empty;

	private bool validIfExist = true;

	private bool fireIfSecondary = true;

	/// <summary>Gets or sets a value that determines if the file will be checked for itsexistence or absence.</summary>
	/// <returns>A Boolean value.</returns>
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

	/// <summary>Gets or sets the document library to search for the file.</summary>
	/// <returns>An SPDocumentLibrary object.</returns>
	public SPDocumentLibrary DocumentLibrary
	{
		get
		{
			return documentLibrary;
		}
		set
		{
			documentLibrary = value;
		}
	}

	/// <summary>Gets or sets the file name extension of the target file.</summary>
	/// <returns>A string that specifies the file name extension.</returns>
	public string AppendFileExtension
	{
		get
		{
			return appendFileExtension;
		}
		set
		{
			appendFileExtension = value;
		}
	}

	public string FolderUrlPart
	{
		get
		{
			return folderUrlPart;
		}
		set
		{
			folderUrlPart = value;
		}
	}

	/// <summary>Gets or sets whether the library validator should be raised if other validators are already raised. </summary>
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
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override bool EvaluateIsValid()
	{
		DataBind();
		if (!FireIfSecondary && !Page.IsValid)
		{
			return true;
		}
		string controlValidationValue = GetControlValidationValue(base.ControlToValidate);
		if (controlValidationValue == null)
		{
			return true;
		}
		bool flag = false;
		string text = SPHttpUtility.HtmlEncode(controlValidationValue);
		if (!string.IsNullOrEmpty(AppendFileExtension) && !controlValidationValue.EndsWith(AppendFileExtension, StringComparison.OrdinalIgnoreCase))
		{
			text += SPHttpUtility.HtmlEncode(AppendFileExtension);
		}
		if (DocumentLibrary != null)
		{
			text = CommonUtilities.ConcatUrls(FolderUrlPart, text);
			text = CommonUtilities.ConcatUrls(DocumentLibrary.RootFolder.Url, text);
			text = CommonUtilities.ConcatUrls(DocumentLibrary.ParentWeb.Url, text);
		}
		try
		{
			using SPSite sPSite = new SPSite(text);
			using SPWeb sPWeb = sPSite.OpenWeb();
			SPFile file = sPWeb.GetFile(text);
			flag = file.Exists;
		}
		catch (UriFormatException)
		{
			flag = false;
		}
		if (validIfExist)
		{
			return flag;
		}
		return !flag;
	}

	/// <summary>Initializes a new instance of the DocumentLibraryFileExistValidator object.</summary>
	public DocumentLibraryFileExistValidator()
	{
	}
}

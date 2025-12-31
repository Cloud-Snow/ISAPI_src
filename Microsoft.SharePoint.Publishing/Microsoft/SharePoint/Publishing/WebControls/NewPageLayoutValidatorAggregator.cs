using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents a control used to validate input for creating new page layout in Master Page Gallery.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class NewPageLayoutValidatorAggregator : ValidatorAggregator
{
	private SPFolder folder;

	private PageLayoutCollection pageLayoutCollection;

	/// <summary>Adds a master page gallery object to the new page layout.</summary>
	[Bindable(true)]
	[Category("Behavior")]
	[DefaultValue("")]
	public PageLayoutCollection PageLayoutCollection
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

	/// <summary>Gets or sets the name of the folder that contains the page layouts.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPFolder" /> that contains the page layouts.</returns>
	[Bindable(true)]
	[Category("Behavior")]
	[DefaultValue("")]
	public SPFolder Folder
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
	protected override void CreateChildControls()
	{
		Controls.Clear();
		InputFormRequiredFieldValidator inputFormRequiredFieldValidator = new InputFormRequiredFieldValidator();
		inputFormRequiredFieldValidator.ID = "InputFormRequiredFieldValidator";
		AddChildValidator(inputFormRequiredFieldValidator);
		UrlNameValidator urlNameValidator = new UrlNameValidator();
		urlNameValidator.ID = "UrlNameValidator";
		AddChildValidator(urlNameValidator);
		PageLayoutValidator pageLayoutValidator = new PageLayoutValidator();
		pageLayoutValidator.ID = "LayoutValidator";
		pageLayoutValidator.PageLayoutCollection = PageLayoutCollection;
		pageLayoutValidator.Folder = Folder;
		pageLayoutValidator.ValidIfExists = false;
		pageLayoutValidator.ErrorMessage = Resources.GetString("ErrorLayoutFileAlreadyExists");
		AddChildValidator(pageLayoutValidator);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.NewPageLayoutValidatorAggregator" />  object.</summary>
	public NewPageLayoutValidatorAggregator()
	{
	}
}

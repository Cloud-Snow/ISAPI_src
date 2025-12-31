using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Specifies a collapsible section of a user input form on a Web control.</summary>
public class CollapsibleFormSection : UserControl
{
	private ITemplate _Template_Title;

	private ITemplate _Template_Controls;

	/// <summary>Specifies a <see cref="T:System.Web.UI.WebControls.Placeholder" /> object that stores a dynamically added title for the collapsible form section.</summary>
	protected PlaceHolder PlaceHolderTitle;

	/// <summary>Specifies a <see cref="T:System.Web.UI.WebControls.Placeholder" /> object that stores dynamically added server controls in the collapsible form section.</summary>
	protected PlaceHolder PlaceHolderControls;

	/// <summary>Specifies a <see cref="T:System.Web.UI.WebControls.Literal" /> object that displays the title of the collapsible form section.</summary>
	protected Literal LiteralTitle;

	/// <summary>Specifies the image that is displayed in the user interface that prompts the user to hide or show the collapsible form section.</summary>
	protected Image ImgHideShow;

	private bool collapsed;

	private string style;

	/// <summary>Gets or sets the title of the template.</summary>
	/// <returns>An ITemplate interface that defines the title of the CollapsibleFormSection.</returns>
	[PersistenceMode(PersistenceMode.InnerProperty)]
	[TemplateContainer(typeof(UserControl))]
	[TemplateInstance(TemplateInstance.Single)]
	public ITemplate Template_Title
	{
		get
		{
			return _Template_Title;
		}
		set
		{
			_Template_Title = value;
		}
	}

	/// <summary>Gets or sets the template that defines the behavior for populating the <see cref="T:Microsoft.Office.Server.Search.WebControls.CollapsibleFormSection" /> control.</summary>
	/// <returns>An ITemplate interface.</returns>
	[PersistenceMode(PersistenceMode.InnerProperty)]
	[TemplateContainer(typeof(UserControl))]
	[TemplateInstance(TemplateInstance.Single)]
	public ITemplate Template_Controls
	{
		get
		{
			return _Template_Controls;
		}
		set
		{
			_Template_Controls = value;
		}
	}

	/// <summary>Gets or sets the value for the title of the collapsible form section.</summary>
	/// <returns>The string that contains the title of the CollapsibleFormSection.</returns>
	public string Title
	{
		get
		{
			if (ViewState["Title"] is string result)
			{
				return result;
			}
			return string.Empty;
		}
		set
		{
			ViewState["Title"] = value;
		}
	}

	/// <summary>Gets or sets the value that determines whether the form section is collapsed.</summary>
	/// <returns>true if the form section is collapsed; otherwise, false.</returns>
	public bool Collapsed
	{
		get
		{
			return collapsed;
		}
		set
		{
			collapsed = value;
		}
	}

	/// <summary>Gets or sets an inline style for the collapsible form section.</summary>
	/// <returns>The string that contains the inline style for the collapsible form section.</returns>
	public string Style
	{
		get
		{
			return style;
		}
		set
		{
			style = value;
		}
	}

	/// <summary>Gets the ImageClientId for the <see cref="F:Microsoft.Office.Server.Search.WebControls.CollapsibleFormSection.ImgHideShow" /> field.</summary>
	/// <returns>The string that contains the ImageClientId.</returns>
	public string ImageClientId => ImgHideShow.ClientID;

	/// <summary>Raises the <see cref="E:System.Web.UI.Control.Init" /> event. </summary>
	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (Template_Title != null)
		{
			PlaceHolderTitle.Controls.Clear();
			Template_Title.InstantiateIn(PlaceHolderTitle);
		}
		if (Template_Controls != null)
		{
			PlaceHolderControls.Controls.Clear();
			Template_Controls.InstantiateIn(PlaceHolderControls);
		}
	}

	/// <summary>Raises an event when the collapsible form is about to be rendered on its containing page.</summary>
	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (Template_Title == null)
		{
			LiteralTitle.Text = SPHttpUtility.HtmlEncode(Title);
		}
		Page.RegisterHiddenField(ClientID + "State", collapsed.ToString(CultureInfo.InvariantCulture).ToUpperInvariant());
		Page.RegisterStartupScript("TestScript", "<script language=\"javascript\">function SectionClicked(clientId) {var fieldId = clientId + 'State'; if(document.getElementById(fieldId).value =='TRUE') {document.getElementById(fieldId).value = 'FALSE';} else {document.getElementById(fieldId).value = 'TRUE';} }</script>");
	}

	/// <summary>Raises the <see cref="E:System.Web.UI.Control.Load" /> event.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (base.IsPostBack && Visible)
		{
			if (Page.Request.Form[ClientID + "State"].Equals("true", StringComparison.OrdinalIgnoreCase))
			{
				collapsed = true;
			}
			else
			{
				collapsed = false;
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.WebControls.CollapsibleFormSection" /> class.</summary>
	public CollapsibleFormSection()
	{
	}
}

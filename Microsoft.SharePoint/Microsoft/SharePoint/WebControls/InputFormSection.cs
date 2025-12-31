using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a section on a Web form that contains one or more input controls.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class InputFormSection : UserControl
{
	private const string c_UserFieldSetSessionName = "InputFormSection_UseFieldset";

	private ITemplate _Template_Title;

	private ITemplate _Template_Description;

	private ITemplate _Template_Controls;

	protected PlaceHolder PlaceHolderTitle;

	protected PlaceHolder PlaceHolderDescription;

	protected PlaceHolder PlaceHolderControls;

	protected Literal LiteralTitle;

	protected Literal LiteralDescription;

	protected Image ImgHideShow;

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

	[PersistenceMode(PersistenceMode.InnerProperty)]
	[TemplateContainer(typeof(UserControl))]
	[TemplateInstance(TemplateInstance.Single)]
	public ITemplate Template_Description
	{
		get
		{
			return _Template_Description;
		}
		set
		{
			_Template_Description = value;
		}
	}

	[PersistenceMode(PersistenceMode.InnerProperty)]
	[TemplateContainer(typeof(UserControl))]
	[TemplateInstance(TemplateInstance.Single)]
	public ITemplate Template_InputFormControls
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

	/// <summary>Sets or returns the title text for the form section.</summary>
	/// <returns>Returns a <see cref="T:System.String" />.</returns>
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

	/// <summary>Sets or returns the descriptive text for the form section.</summary>
	/// <returns>Returns a <see cref="T:System.String" /></returns>
	public string Description
	{
		get
		{
			if (ViewState["Description"] is string result)
			{
				return result;
			}
			return string.Empty;
		}
		set
		{
			ViewState["Description"] = value;
		}
	}

	internal bool UseFieldset
	{
		get
		{
			object obj = ViewState["InputFormSection_UseFieldset"];
			if (obj == null)
			{
				return false;
			}
			return (bool)obj;
		}
		set
		{
			ViewState["InputFormSection_UseFieldset"] = value;
			if (value)
			{
				base.Attributes["InputFormSection_UseFieldset"] = "1";
			}
			else
			{
				base.Attributes.Remove("InputFormSection_UseFieldset");
			}
		}
	}

	/// <summary>Returns or sets a value that represents whether a user can collapse the form section.</summary>
	/// <returns>Returns a <see cref="T:System.Bool" /></returns>
	public bool Collapsible
	{
		get
		{
			object obj = ViewState["Collapsible"];
			if (obj == null)
			{
				return false;
			}
			return (bool)obj;
		}
		set
		{
			ViewState["Collapsible"] = value;
		}
	}

	/// <summary>Returns or sets a value that represents whether a the section is initially collapsed.</summary>
	/// <returns>Returns a <see cref="T:System.Bool" /></returns>
	public bool Collapsed
	{
		get
		{
			object obj = ViewState["Collapsed"];
			if (obj == null)
			{
				return false;
			}
			return (bool)obj;
		}
		set
		{
			ViewState["Collapsed"] = value;
		}
	}

	public bool Padding
	{
		get
		{
			object obj = ViewState["Padding"];
			if (obj == null)
			{
				return true;
			}
			return (bool)obj;
		}
		set
		{
			ViewState["Padding"] = value;
		}
	}

	public bool TopBorder
	{
		get
		{
			object obj = ViewState["TopBorder"];
			if (obj == null)
			{
				return true;
			}
			return (bool)obj;
		}
		set
		{
			ViewState["TopBorder"] = value;
		}
	}

	public bool TopPadding
	{
		get
		{
			object obj = ViewState["TopPadding"];
			if (obj == null)
			{
				return true;
			}
			return (bool)obj;
		}
		set
		{
			ViewState["TopPadding"] = value;
		}
	}

	public string ImageClientId => ImgHideShow.ClientID;

	/// <summary>Returns an object that contains the input controls contained within the form section.</summary>
	/// <returns>Returns a <see cref="T:System.Web.UI.Control" />.</returns>
	public Control InputFormControlContainer => PlaceHolderControls;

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
		if (Template_Description != null)
		{
			PlaceHolderDescription.Controls.Clear();
			Template_Description.InstantiateIn(PlaceHolderDescription);
		}
		if (Template_InputFormControls != null)
		{
			PlaceHolderControls.Controls.Clear();
			Template_InputFormControls.InstantiateIn(PlaceHolderControls);
		}
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (Template_Title == null)
		{
			LiteralTitle.Text = SPHttpUtility.HtmlEncode(Title);
		}
		if (Template_Description == null)
		{
			LiteralDescription.Text = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Description);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.InputFormSection" /> class.</summary>
	protected InputFormSection()
	{
	}
}

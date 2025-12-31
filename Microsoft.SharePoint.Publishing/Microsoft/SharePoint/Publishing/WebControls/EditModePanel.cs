using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Provides a container that shows or hides its child controls based on the mode of the page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Designer(typeof(EditModePanelDesigner))]
[ParseChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ToolboxData("<{0}:EditModePanel runat=server></{0}:EditModePanel>")]
public sealed class EditModePanel : Panel, INamingContainer, IParserAccessor
{
	private bool shouldRender;

	/// <summary>Gets or sets a value that indicates whether this control will render an outer &lt;DIV&gt; element.</summary>
	[Category("Appearance")]
	[DefaultValue(false)]
	public bool SuppressTag
	{
		get
		{
			object obj = ViewState["RenderTag"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return false;
		}
		set
		{
			ViewState["RenderTag"] = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether this control is visible in Edit mode or Display mode.</summary>
	[Category("Important")]
	[DefaultValue(PageDisplayMode.Edit)]
	public PageDisplayMode PageDisplayMode
	{
		get
		{
			object obj = ViewState["PageDisplayMode"];
			if (obj != null)
			{
				return (PageDisplayMode)obj;
			}
			return PageDisplayMode.Edit;
		}
		set
		{
			ViewState["PageDisplayMode"] = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditModePanel" /> class.</summary>
	public EditModePanel()
	{
	}

	private void calculateShouldRender()
	{
		if (!ConsoleUtilities.CheckPermissions(SPBasePermissions.EditListItems))
		{
			shouldRender = false;
			if (PageDisplayMode.Display == PageDisplayMode)
			{
				SPControlMode contextualFormModeFromPostedForm = ConsoleUtilities.GetContextualFormModeFromPostedForm();
				if (SPControlMode.Display == contextualFormModeFromPostedForm)
				{
					shouldRender = true;
				}
			}
		}
		else
		{
			SPControlMode contextualFormModeFromPostedForm2 = ConsoleUtilities.GetContextualFormModeFromPostedForm();
			if (SPControlMode.Display == contextualFormModeFromPostedForm2 && PageDisplayMode.Display == PageDisplayMode)
			{
				shouldRender = true;
			}
			else if (SPControlMode.Edit == contextualFormModeFromPostedForm2 && PageDisplayMode.Edit == PageDisplayMode)
			{
				shouldRender = true;
			}
			else
			{
				shouldRender = false;
			}
		}
		Visible = shouldRender;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void AddParsedSubObject(object obj)
	{
		calculateShouldRender();
		if (shouldRender)
		{
			base.AddParsedSubObject(obj);
		}
	}

	/// <summary>Renders the HTML opening tag of the control to the specified writer if enabled.</summary>
	/// <param name="writer"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RenderBeginTag(HtmlTextWriter writer)
	{
		if (!SuppressTag)
		{
			base.RenderBeginTag(writer);
		}
	}

	/// <summary>Renders the HTML closing tag of the control to the specified writer..</summary>
	/// <param name="writer">A <see cref="T:System.Web.UI.HtmlTextWriter" /> that represents the output stream to render HTML content on the client.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RenderEndTag(HtmlTextWriter writer)
	{
		if (!SuppressTag)
		{
			base.RenderEndTag(writer);
		}
	}
}

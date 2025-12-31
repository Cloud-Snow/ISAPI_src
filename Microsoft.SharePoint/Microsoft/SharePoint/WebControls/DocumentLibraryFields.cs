using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the document library form fields.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(true)]
[PersistChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DocumentLibraryFields : FormComponent
{
	/// <summary>Gets the default rendering template for folder operations.</summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template in an .ascx file.</returns>
	protected override string DefaultTemplateName => "FileFormFields";

	/// <summary>Gets the default rendering template for file upload operations.</summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template in an .ascx file.</returns>
	protected override string DefaultAlternateTemplateName => "FolderFormFields";

	public override bool ComponentRequiresPostback => false;

	/// <summary>Gets or sets a value that indicates whether the field is visible.</summary>
	/// <returns>true if the field is visible; otherwise, false.</returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (base.ItemContext.InSavePostBack)
			{
				return false;
			}
			if (!base.ItemContext.FormContext.IsFolder && base.List != null && base.List.BaseType != SPBaseType.DocumentLibrary)
			{
				return false;
			}
			SPContentTypeId parent = base.ItemContext.ListItem.ContentTypeId.Parent;
			if (parent.Equals(SPBuiltInContentTypeId.Message) || parent.Equals(SPBuiltInContentTypeId.Discussion))
			{
				return false;
			}
			return base.Visible;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.Visible = value;
		}
	}

	/// <summary>Gets the template that renders the DocumentLibraryFields control in the current context.</summary>
	/// <returns>An ITemplate object that renders the control.</returns>
	protected override ITemplate ControlTemplate
	{
		get
		{
			if (base.ItemContext.FormContext.IsFolder)
			{
				return base.AlternateTemplate;
			}
			return base.Template;
		}
	}

	/// <summary>Initializes a new instance of the DocumentLibraryFields component.</summary>
	public DocumentLibraryFields()
	{
	}
}

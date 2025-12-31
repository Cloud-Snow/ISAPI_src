using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Conditionally renders the name of a field as a label by using a <see cref="T:Microsoft.SharePoint.RenderingTemplate" /> control. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(true)]
[PersistChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FieldLabel : FieldMetadata
{
	private string m_displayTemplateName;

	private ITemplate m_displayTemplate;

	/// <summary>Gets the name of the default rendering template for modes other than display. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template. </returns>
	protected override string DefaultTemplateName => "FieldLabelDefault";

	/// <summary>Gets the name of the default alternate rendering template. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template. </returns>
	protected override string DefaultAlternateTemplateName => "FieldLabelRequired";

	/// <summary>Gets the name of the default rendering template for display mode. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template. </returns>
	protected virtual string DefaultDisplayTemplateName => "FieldLabelForDisplay";

	/// <summary>Gets or sets the name of the <see cref="T:System.Web.UI.ITemplate" /> object that is used for display mode. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template. </returns>
	public string DisplayTemplateName
	{
		get
		{
			if (m_displayTemplateName == null)
			{
				m_displayTemplateName = DefaultDisplayTemplateName;
			}
			return m_displayTemplateName;
		}
		set
		{
			m_displayTemplateName = value;
		}
	}

	/// <summary>Gets or sets the <see cref="T:System.Web.UI.ITemplate" /> object that is used for display mode. </summary>
	/// <returns>A <see cref="T:System.Web.UI.ITemplate" /> object that renders the control.</returns>
	[TemplateContainer(typeof(FormComponent))]
	public ITemplate DisplayTemplate
	{
		get
		{
			if (m_displayTemplate == null && DisplayTemplateName != null)
			{
				m_displayTemplate = SPControlTemplateManager.GetTemplateByName(DisplayTemplateName);
			}
			return m_displayTemplate;
		}
		set
		{
			m_displayTemplate = value;
		}
	}

	/// <summary>Gets the template that renders the field label in the current context. </summary>
	/// <returns>A <see cref="T:System.Web.UI.ITemplate" /> that renders the control.</returns>
	protected override ITemplate ControlTemplate
	{
		get
		{
			if (Field == null)
			{
				return null;
			}
			if (base.ControlMode == SPControlMode.Display)
			{
				return DisplayTemplate;
			}
			if (Field.Required)
			{
				return base.AlternateTemplate;
			}
			return base.Template;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.FieldLabel" /> class.</summary>
	public FieldLabel()
	{
	}
}

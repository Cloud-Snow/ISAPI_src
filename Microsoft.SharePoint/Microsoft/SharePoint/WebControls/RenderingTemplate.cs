using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a hybrid <see cref="T:System.Web.UI.Control" />-<see cref="T:System.Web.UI.ITemplate" /> object that can serve as a template for classes derived from <see cref="T:Microsoft.SharePoint.WebControls.TemplateBasedControl" /> and can be manipulated, and called from .aspx pages, as any other control. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(true)]
[PersistChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class RenderingTemplate : Control
{
	private ITemplate m_renderTemplate;

	/// <summary>Gets or sets the template that the <see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" /> control represents.</summary>
	[PersistenceMode(PersistenceMode.InnerProperty)]
	[TemplateContainer(typeof(RenderingTemplateContainer))]
	public ITemplate Template
	{
		get
		{
			return m_renderTemplate;
		}
		set
		{
			m_renderTemplate = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" /> class. </summary>
	public RenderingTemplate()
	{
	}
}

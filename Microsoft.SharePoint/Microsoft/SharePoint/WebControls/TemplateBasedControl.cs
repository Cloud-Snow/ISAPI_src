using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a control that is defined by a template rather than by the schema of the list. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(true)]
[PersistChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TemplateBasedControl : SPControl, INamingContainer
{
	private SPContext m_renderContext;

	private SPWeb m_web;

	private string m_templateName;

	private string m_alternateTemplateName;

	private ITemplate m_template;

	private ITemplate m_customTemplate;

	private ITemplate m_alternateTemplate;

	private ITemplate m_customAlternateTemplate;

	private TemplateContainer m_templateContainer;

	private TemplateOverride m_templateOverride;

	/// <summary>Gets or sets the Windows SharePoint Services context in which the control is rendered.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPContext" /> object that represents the context in which the control is rendered. The default is the value of the <see cref="P:Microsoft.SharePoint.SPContext.Current" /> property.</returns>
	public SPContext RenderContext
	{
		get
		{
			if (m_renderContext == null)
			{
				TemplateBasedControl parentTemplateBasedControl = GetParentTemplateBasedControl(this);
				if (parentTemplateBasedControl != null)
				{
					m_renderContext = parentTemplateBasedControl.RenderContext;
				}
				else
				{
					m_renderContext = SPContext.Current;
				}
			}
			return m_renderContext;
		}
		set
		{
			m_renderContext = value;
		}
	}

	/// <summary>Gets the site of the control's rendering context; which is the value of the <see cref="P:Microsoft.SharePoint.SPContext.Web" /> property of the object held by the <see cref="P:Microsoft.SharePoint.TemplateBasedControl.RenderContext" /> property.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site (not site collection) of the control's rendering context. </returns>
	public virtual SPWeb Web
	{
		get
		{
			if (m_web == null)
			{
				if (m_renderContext != null)
				{
					m_web = m_renderContext.Web;
				}
				else
				{
					m_web = SPControl.GetContextWeb(Context);
				}
			}
			return m_web;
		}
	}

	public override int Version
	{
		get
		{
			return Web.UIVersion;
		}
		set
		{
		}
	}

	/// <summary>Gets the name of the default rendering template. </summary>
	/// <returns>A <see cref="T:System.String" /> object that names a rendering template. </returns>
	protected virtual string DefaultTemplateName => null;

	/// <summary>Gets the name of the default alternate rendering template. </summary>
	/// <returns>A <see cref="T:System.String" /> object that names a rendering template. </returns>
	protected virtual string DefaultAlternateTemplateName => null;

	/// <summary>Gets or sets the name of the control's rendering template. </summary>
	/// <returns>A <see cref="T:System.String" /> object that represents the name of a rendering template that renders the control. The default is null. </returns>
	public string TemplateName
	{
		get
		{
			if (m_templateName == null)
			{
				m_templateName = DefaultTemplateName;
			}
			return m_templateName;
		}
		set
		{
			m_templateName = value;
		}
	}

	/// <summary>Gets or sets the name of a rendering template that can be used in contexts in which the template named by the <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.TemplateName" /> property would be inappropriate.</summary>
	/// <returns>A <see cref="T:System.String" /> object that represents the name of a rendering template that renders the control in special contexts. The default is null. </returns>
	public string AlternateTemplateName
	{
		get
		{
			if (m_alternateTemplateName == null)
			{
				m_alternateTemplateName = DefaultAlternateTemplateName;
			}
			return m_alternateTemplateName;
		}
		set
		{
			m_alternateTemplateName = value;
		}
	}

	/// <summary>Gets or sets the template that renders the control. </summary>
	/// <returns>An <see cref="T:System.Web.UI.ITemplate" /> object that renders the control.</returns>
	[TemplateContainer(typeof(TemplateBasedControl))]
	public ITemplate Template
	{
		get
		{
			if (m_template == null && TemplateName != null)
			{
				m_template = SPControlTemplateManager.GetTemplateByName(TemplateName);
			}
			return m_template;
		}
		set
		{
			m_template = value;
		}
	}

	/// <summary>Gets or sets a custom template.</summary>
	/// <returns>A <see cref="T:System.Web.UI.ITemplate" /> object that renders the control.</returns>
	[PersistenceMode(PersistenceMode.InnerProperty)]
	[TemplateContainer(typeof(TemplateBasedControl))]
	public ITemplate CustomTemplate
	{
		get
		{
			return m_customTemplate;
		}
		set
		{
			m_customTemplate = value;
			m_template = value;
		}
	}

	/// <summary>Gets or sets the template that renders the control in contexts, such as a particular form, in which rendering the control with the <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.Template" /> property would be inappropriate.</summary>
	/// <returns>A <see cref="T:System.Web.UI.ITemplate" /> object that renders the control.</returns>
	[TemplateContainer(typeof(TemplateContainer))]
	public ITemplate AlternateTemplate
	{
		get
		{
			if (m_alternateTemplate == null && AlternateTemplateName != null)
			{
				m_alternateTemplate = SPControlTemplateManager.GetTemplateByName(AlternateTemplateName);
			}
			return m_alternateTemplate;
		}
		set
		{
			m_alternateTemplate = value;
		}
	}

	/// <summary>Gets or sets a custom alternate template. </summary>
	/// <returns>A <see cref="T:System.Web.UI.ITemplate" /> object that renders the control.</returns>
	[PersistenceMode(PersistenceMode.InnerProperty)]
	[TemplateContainer(typeof(TemplateContainer))]
	public ITemplate CustomAlternateTemplate
	{
		get
		{
			return m_customAlternateTemplate;
		}
		set
		{
			m_customAlternateTemplate = value;
			m_alternateTemplate = value;
		}
	}

	/// <summary>Gets the template that renders the control in the current context. </summary>
	/// <returns>A <see cref="T:System.Web.UI.ITemplate" /> object that renders the control.</returns>
	protected virtual ITemplate ControlTemplate => Template;

	/// <summary>Gets the container control that instantiates the content template.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.TemplateContainer" /> object that instantiates the content template.</returns>
	public virtual TemplateContainer TemplateContainer
	{
		get
		{
			if (m_templateContainer == null)
			{
				m_templateContainer = new TemplateContainer();
			}
			return m_templateContainer;
		}
	}

	/// <summary>Gets or sets a value indicating whether the template referred to by the <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.Template" /> property or the one referred to by the <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.AlternateTemplate" /> property should be instantiated by the <see cref="M:Microsoft.SharePoint.WebControls.TemplateBasedControl.CreateChildControls" /> method.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.TemplateOverride" /> value that indicates whether a <see cref="T:Microsoft.SharePoint.WebControls.TemplateBasedControl" /> object should render either its <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.Template" /> or <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.AlternateTemplate" /> or, whether it should let the logic of its own <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.ControlTemplate" /> property determine which template is rendered.</returns>
	protected TemplateOverride TemplateOverride
	{
		get
		{
			return m_templateOverride;
		}
		set
		{
			m_templateOverride = value;
		}
	}

	/// <summary>Gets an object that contains the child controls of the <see cref="T:Microsoft.SharePoint.WebControls.TemplateBasedControl" /> object. </summary>
	/// <returns>A <see cref="T:System.Web.UI.ControlCollection" /> object that represents the child controls.</returns>
	public override ControlCollection Controls
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			EnsureChildControls();
			return base.Controls;
		}
	}

	/// <summary>Gets the parent <see cref="T:Microsoft.SharePoint.WebControls.TemplateBasedControl" /> object, if any, of the specified control. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.TemplateBasedControl" /> object that is the parent or closest <see cref="T:Microsoft.SharePoint.WebControls.TemplateBasedControl" /> object ancestor of the <paramref name="control" /> parameter. </returns>
	/// <param name="control">The <see cref="T:System.Web.UI.Control" /> object whose parent is needed.</param>
	public static TemplateBasedControl GetParentTemplateBasedControl(Control control)
	{
		if (control != null)
		{
			Control parent = control.Parent;
			while (parent != null && !(parent is HtmlForm))
			{
				if (parent is TemplateBasedControl)
				{
					return (TemplateBasedControl)parent;
				}
				parent = parent.Parent;
			}
		}
		return null;
	}

	/// <summary>Represents the method that handles the <see cref="E:System.Web.UI.Control.Load" /> event of a <see cref="T:Microsoft.SharePoint.WebControls.SPControl" /> object. </summary>
	/// <param name="e">An <see cref="T:System.EventArgs" /> object that contains the event data. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		EnsureChildControls();
	}

	/// <summary>Creates the child controls of the <see cref="T:Microsoft.SharePoint.WebControls.TemplateBasedControl" /> class.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		List<ITemplate> list = new List<ITemplate>();
		if (TemplateOverride == TemplateOverride.None && ControlTemplate != null)
		{
			list.Add(ControlTemplate);
		}
		else if (TemplateOverride == TemplateOverride.Template || (TemplateOverride == TemplateOverride.Both && Template != null))
		{
			list.Add(Template);
		}
		else if (TemplateOverride == TemplateOverride.AlternateTemplate || (TemplateOverride == TemplateOverride.Both && AlternateTemplate != null))
		{
			list.Add(AlternateTemplate);
		}
		if (list.Count > 0)
		{
			Controls.Clear();
			foreach (ITemplate item in list)
			{
				if (item != null && TemplateContainer != null)
				{
					item.InstantiateIn(TemplateContainer);
				}
			}
			Controls.Add(TemplateContainer);
		}
		else
		{
			base.CreateChildControls();
		}
	}

	/// <summary>Renders the control on the page. </summary>
	/// <param name="output">The object that writes the HTML that is to be rendered.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		EnsureChildControls();
		base.Render(output);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.TemplateBasedControl" /> class. </summary>
	public TemplateBasedControl()
	{
	}
}

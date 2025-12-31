namespace Microsoft.SharePoint.WebControls;

/// <summary>Specifies whether a <see cref="T:Microsoft.SharePoint.WebControls.TemplateBasedControl" /> object should render its <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.Template" /> or <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.AlternateTemplate" /> or whether it should let the logic of its own <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.ControlTemplate" /> determine whether its <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.Template" /> or <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.AlternateTemplate" /> is rendered. </summary>
public enum TemplateOverride
{
	/// <summary>Let the control template decide.</summary>
	None,
	/// <summary>Render the <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.Template" />.</summary>
	Template,
	/// <summary>Render the <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.AlternateTemplate" />.</summary>
	AlternateTemplate,
	/// <summary>Render <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.Template" /> unless it is null; else render <see cref="P:Microsoft.SharePoint.WebControls.TemplateBasedControl.AlternateTemplate" />. </summary>
	Both
}

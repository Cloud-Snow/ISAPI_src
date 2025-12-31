using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.HtmlControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>Renders a field on a form page (not a list view page) that represents the collection of content types on the current top-level Web site by using a <see cref="T:Microsoft.SharePoint.WebControls.GroupedDropDownList" /> child control.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentTypeIdField : BaseFieldControl
{
	private GroupedDropDownList selector;

	/// <summary>Gets the default template name for this control.</summary>
	protected override string DefaultTemplateName => "ContentTypeIdField";

	/// <summary>Gets or sets the field value for this field. The value should be of type <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldValue" />.</summary>
	public override object Value
	{
		get
		{
			EnsureChildControls();
			SPContentTypeId id = new SPContentTypeId(selector.Value.Trim());
			return new ContentTypeIdFieldValue(SPContext.Current.Site.RootWeb.ContentTypes[id]);
		}
		set
		{
			CommonUtilities.ConfirmNotNull(value, "value");
			EnsureChildControls();
			ContentTypeIdFieldValue contentTypeIdFieldValue = (ContentTypeIdFieldValue)value;
			CommonUtilities.ConfirmNotNull(contentTypeIdFieldValue, "(ContentTypeIdFieldValue)value");
			CommonUtilities.ConfirmNotNull(contentTypeIdFieldValue.Id, "((ContentTypeIdFieldValue)value).Id");
			selector.Value = contentTypeIdFieldValue.Id.ToString();
		}
	}

	/// <summary>Sets focus to the <see cref="T:Microsoft.SharePoint.WebControls.GroupedDropDownList" /> child of this control. If no child control exists, a child control is created. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Focus()
	{
		EnsureChildControls();
		selector.Focus();
	}

	/// <summary>Override of <see cref="T:System.Web.UI.CreateChildControls" />.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (Field == null)
		{
			return;
		}
		base.CreateChildControls();
		if (base.ControlMode == SPControlMode.Display)
		{
			return;
		}
		selector = (GroupedDropDownList)TemplateContainer.FindControl("selector");
		if (selector == null)
		{
			throw new ArgumentException("Corrupted ContentTypeIdField template - missing selector.");
		}
		if (TemplateContainer.FindControl("SelectGroup") is HtmlControl htmlControl)
		{
			htmlControl.Attributes["tabindex"] = TabIndex.ToString();
		}
		if (TemplateContainer.FindControl("SelectCandidate") is HtmlControl htmlControl2)
		{
			htmlControl2.Attributes["tabindex"] = TabIndex.ToString();
		}
		SPWeb rootWeb = SPContext.Current.Site.RootWeb;
		SPContentTypeCollection contentTypes = rootWeb.ContentTypes;
		foreach (SPContentType item in contentTypes)
		{
			selector.AddChoice(item.Id.ToString(), item.Name, item.Description, item.Group);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdField" /> class.</summary>
	public ContentTypeIdField()
	{
	}
}

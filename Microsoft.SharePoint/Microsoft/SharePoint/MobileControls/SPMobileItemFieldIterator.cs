using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders the fields in the current list item by creating the controls for each field, subject to certain exclusions.  </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileItemFieldIterator : SPMobileComponent
{
	private ControlCollection m_directionPanelChildren;

	private List<SPFieldType> m_excludedFormFields = new List<SPFieldType>
	{
		SPFieldType.CrossProjectLink,
		SPFieldType.GridChoice
	};

	/// <summary>Gets or sets the name of the template for the symbols that visually separate the fields from each other when rendered.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the template that defines the separator characters.</returns>
	public virtual string FieldSeparatorTemplateName { get; set; }

	/// <summary>Gets a key that is used to look up, in the mobile web.config file, the maximum number of fields that can be shown on the mobile form.</summary>
	/// <returns>A <see cref="T:System.String" /> representing the lookup key. Unless overridden in a derived class, <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileItemFieldIterator.SubControlNumberLimitKey" /> returns "mobile_fieldnumberlimitforinputform".</returns>
	protected override string SubControlNumberLimitKey => "mobile_fieldnumberlimitforinputform";

	/// <summary>Gets a value indicating whether only the first n child components or controls are rendered, where n is the value of <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComponent.SubControlNumberLimit" />, the mobile rendering limit.</summary>
	/// <returns>true if the rendering limit is honored; otherwise, false. </returns>
	protected override bool NeedEllipsisRendering => IsEllipsisRenderingPageType;

	/// <summary>Gets the name of the default template for the current list. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the list's default template.</returns>
	public override string DefaultTemplateName => "MobileItemFieldIterator";

	/// <summary>Gets the collection of list fields for the current form.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> of the fields for the current form. For example, if the current form creates new list items, <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileItemFieldIterator.ListFormFields" /> returns the collection of all the list fields on the New form.</returns>
	protected virtual SPFieldCollection ListFormFields
	{
		get
		{
			if (List == null || List.Fields == null)
			{
				return null;
			}
			SPFieldCollection fields = List.Fields;
			string fieldName = "ContentType";
			if (fields.ContainsField(fieldName) && List.ContentTypes != null)
			{
				SPContentType sPContentType = null;
				if (PageType == PAGETYPE.PAGE_NEWFORM)
				{
					sPContentType = List.ContentTypes[0];
				}
				else if (ListItem != null)
				{
					object obj = ListItem[fieldName];
					string name = Convert.ToString(obj, CultureInfo.InvariantCulture);
					sPContentType = List.ContentTypes[name];
				}
				if (sPContentType != null)
				{
					return sPContentType.Fields;
				}
			}
			return fields;
		}
	}

	protected ControlCollection DirectionPanelChildren
	{
		get
		{
			if (m_directionPanelChildren == null)
			{
				return Controls;
			}
			return m_directionPanelChildren;
		}
	}

	internal virtual bool RenderModerationStatusField => true;

	/// <summary>Creates controls for each field to be rendered on the mobile form or mobile list view page. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (View != null && List != null)
		{
			Controls.Clear();
			if (IsView)
			{
				CreateChildControlsForListView();
			}
			else if (IsForm)
			{
				CreateChildControlsForListForm();
				CreateChildControlsForAttachments();
			}
		}
	}

	internal void InstantiateFormFieldSeparator()
	{
		SPMobileUtility.InstantiateSeparatorTemplate(FieldSeparatorTemplateName, DirectionPanelChildren, weightless: true);
	}

	internal void InstantiateFormField(SPField targetField)
	{
		TemplateName = DefaultTemplateName;
		if (Template != null)
		{
			SPMobileTemplateContainer sPMobileTemplateContainer = new SPMobileTemplateContainer();
			sPMobileTemplateContainer.Field = targetField;
			Template.InstantiateIn(sPMobileTemplateContainer);
			TryCreateFieldDirectionPanel(SPMobileUtility.GetFieldDirection(List, targetField));
			DirectionPanelChildren.Add(sPMobileTemplateContainer);
		}
	}

	protected void TryCreateFieldDirectionPanel(SPMobileTextDirection direction)
	{
		if (direction == SPMobileTextDirection.None)
		{
			m_directionPanelChildren = Controls;
			return;
		}
		SPMobileControlContainer sPMobileControlContainer = new SPMobileControlContainer();
		sPMobileControlContainer.Direction = direction;
		Controls.Add(sPMobileControlContainer);
		m_directionPanelChildren = sPMobileControlContainer.Controls;
	}

	/// <summary>Creates a control for the moderation status (for example, "approved") for the current list item.</summary>
	protected virtual void CreateChildControlsForModStat()
	{
		if (!RenderModerationStatusField || List == null || List.Fields == null)
		{
			return;
		}
		string strName = "_ModerationStatus";
		SPField fieldByInternalName = List.Fields.GetFieldByInternalName(strName, bThrowException: false);
		if (fieldByInternalName != null && List.EnableModeration)
		{
			string fieldValueAsText = fieldByInternalName.GetFieldValueAsText(Item[fieldByInternalName.InternalName]);
			if (!string.IsNullOrEmpty(fieldValueAsText) && PageType == PAGETYPE.PAGE_DISPLAYFORM)
			{
				InstantiateFormFieldSeparator();
				InstantiateFormField(fieldByInternalName);
			}
		}
	}

	/// <summary>Create controls for each attachment to the list item shown on the current form.</summary>
	protected virtual void CreateChildControlsForAttachments()
	{
		if (List == null || List.Fields == null)
		{
			return;
		}
		string strName = "Attachments";
		SPField fieldByInternalName = List.Fields.GetFieldByInternalName(strName, bThrowException: false);
		if (fieldByInternalName != null)
		{
			string fieldValueAsText = fieldByInternalName.GetFieldValueAsText(Item[fieldByInternalName.InternalName]);
			if (!string.IsNullOrEmpty(fieldValueAsText) && Convert.ToBoolean(fieldValueAsText, CultureInfo.InvariantCulture) && (PageType == PAGETYPE.PAGE_EDITFORM || PageType == PAGETYPE.PAGE_DISPLAYFORM))
			{
				InstantiateFormFieldSeparator();
				InstantiateFormField(fieldByInternalName);
			}
		}
	}

	/// <summary>Create controls for each field shown on the current form.</summary>
	protected virtual void CreateChildControlsForListForm()
	{
		if (ListFormFields == null)
		{
			return;
		}
		int num = 0;
		bool flag = false;
		foreach (SPField listFormField in ListFormFields)
		{
			if (listFormField != null && !IsFormFieldExcluded(listFormField) && listFormField.Type != SPFieldType.Attachments)
			{
				if (NeedEllipsisRendering && num >= SubControlNumberLimit)
				{
					break;
				}
				num++;
				if (flag)
				{
					InstantiateFormFieldSeparator();
				}
				else
				{
					flag = true;
				}
				InstantiateFormField(listFormField);
			}
		}
		if (!NeedEllipsisRendering || num < SubControlNumberLimit)
		{
			CreateChildControlsForModStat();
		}
	}

	/// <summary>Gets a value that indicates whether the specified <see cref="T:Microsoft.SharePoint.SPField" /> is visible on the current mobile form or mobile list view page. </summary>
	/// <returns>Returns true if the field is visible on the current form or page; otherwise, false. </returns>
	/// <param name="field">The <see cref="T:Microsoft.SharePoint.SPField" /> whose visibility is reported. </param>
	protected virtual bool IsVisibleField(SPField field)
	{
		if (field.Hidden)
		{
			return false;
		}
		bool flag = PageType == PAGETYPE.PAGE_NEWFORM && field.ShowInNewForm.Equals(false);
		bool flag2 = PageType == PAGETYPE.PAGE_EDITFORM && field.ShowInEditForm.Equals(false);
		bool flag3 = PageType == PAGETYPE.PAGE_DISPLAYFORM && field.ShowInDisplayForm.Equals(false);
		if (flag || flag2 || flag3)
		{
			return false;
		}
		bool flag4 = PageType == PAGETYPE.PAGE_DISPLAYFORM;
		if (field.ReadOnlyField && (field.Type != SPFieldType.Calculated || !flag4))
		{
			if (field.Type == SPFieldType.Lookup && flag4)
			{
				SPFieldLookup sPFieldLookup = field as SPFieldLookup;
				if (sPFieldLookup.CountRelated || sPFieldLookup.IsDependentLookup)
				{
					return true;
				}
			}
			if (field.HasExternalDataSource && field.ShowInDisplayForm.HasValue && field.ShowInDisplayForm.Value)
			{
				return true;
			}
			return false;
		}
		return true;
	}

	/// <summary>Creates controls for each field that is not excluded from a list view page.</summary>
	protected virtual void CreateChildControlsForListView()
	{
		string fieldSeparatorTemplateName = FieldSeparatorTemplateName;
		bool flag = SPMobileUtility.IsValidTemplateName(fieldSeparatorTemplateName);
		bool flag2 = false;
		foreach (string viewField in View.ViewFields)
		{
			SPField fieldByInternalName = List.Fields.GetFieldByInternalName(viewField);
			if (SPMobileUtility.IsViewFieldExcluded(fieldByInternalName))
			{
				continue;
			}
			if (flag2)
			{
				if (flag)
				{
					TemplateName = fieldSeparatorTemplateName;
					if (Template != null)
					{
						SPMobileTemplateContainer sPMobileTemplateContainer = new SPMobileTemplateContainer();
						Template.InstantiateIn(sPMobileTemplateContainer);
						DirectionPanelChildren.Add(sPMobileTemplateContainer);
					}
				}
			}
			else
			{
				flag2 = true;
			}
			InstantiateFormField(fieldByInternalName);
		}
	}

	/// <summary>Gets a value that indicates whether the specified <see cref="T:Microsoft.SharePoint.SPField" /> is excluded from the rendered fields of a mobile list view page. </summary>
	/// <returns>Returns true if the field is excluded; otherwise, false. </returns>
	/// <param name="field">The <see cref="T:Microsoft.SharePoint.SPField" /> whose exclusion status is reported. </param>
	[Obsolete("Use SPMobileUtility.IsViewFieldExcluded(SPField) instead.")]
	protected virtual bool IsViewFieldExcluded(SPField field)
	{
		if (field.Type == SPFieldType.Attachments || field.Type == SPFieldType.CrossProjectLink || field.Type == SPFieldType.Recurrence || (field.Type == SPFieldType.Boolean && field.InternalName == "Confidential") || (field.Type == SPFieldType.Computed && !IsComputedFieldSupported(field)))
		{
			return true;
		}
		return false;
	}

	/// <summary>Gets a value that indicates whether the specified <see cref="T:Microsoft.SharePoint.SPField" /> is one of the computed type fields that can be rendered on a mobile list view page. </summary>
	/// <returns>Returns true if the field is a computed type that can be rendered in a mobile list view page; otherwise, false. </returns>
	/// <param name="field">The <see cref="T:Microsoft.SharePoint.SPField" /> whose supported status is reported. </param>
	[Obsolete("Use SPMobileUtility.IsSupportedComputedField(SPField) instead.")]
	protected virtual bool IsComputedFieldSupported(SPField field)
	{
		return SPMobileUtility.IsSupportedComputedField(field);
	}

	/// <summary>Gets a value that indicates whether the specified <see cref="T:Microsoft.SharePoint.SPField" /> is excluded from the rendered fields of a particular list item on a mobile form. </summary>
	/// <returns>Returns true if the field is excluded; otherwise, false. </returns>
	/// <param name="field">The <see cref="T:Microsoft.SharePoint.SPField" /> whose exclusion status is reported. </param>
	protected virtual bool IsFormFieldExcluded(SPField field)
	{
		if (field == null)
		{
			throw new ArgumentNullException("field");
		}
		if (m_excludedFormFields.Contains(field.Type))
		{
			return true;
		}
		bool flag = field.Type == SPFieldType.Computed && field.InternalName == "ContentType";
		bool flag2 = field.Type == SPFieldType.Integer && field.InternalName == "RelatedIssue";
		bool flag3 = field.Type == SPFieldType.Computed && field.InternalName == "PreviewOnForm";
		bool flag4 = field.InternalName == "Facilities";
		bool flag5 = field.InternalName == "FreeBusy";
		bool flag6 = field.InternalName == "Overbook";
		if (!IsVisibleField(field) || flag || flag2 || flag3 || flag4 || flag5 || flag6)
		{
			return true;
		}
		return false;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileItemFieldIterator" /> class. </summary>
	public SPMobileItemFieldIterator()
	{
	}
}

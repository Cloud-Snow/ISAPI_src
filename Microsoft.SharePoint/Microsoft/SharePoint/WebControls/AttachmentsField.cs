using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Renders a field to which a file is attached on a form page (not a list view page). </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class AttachmentsField : BaseFieldControl
{
	/// <summary>Gets or sets the name of the template that controls the rendering of the <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object in display mode; that is, when it is not on a New or Edit form. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template. </returns>
	public override string DisplayTemplateName => "AttachmentsField";

	/// <summary>Gets the name of the default rendering template for <see cref="T:Microsoft.SharePoint.WebControls.AttachmentsField" /> controls. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template in an .ascx file in the folder C:\program files\common files\microsoft shared\web server extensions\12\template\controltemplates. </returns>
	protected override string DefaultTemplateName => "AttachmentsField";

	/// <summary>When overridden in a derived class, gets or sets the value of the field in the UI. </summary>
	/// <returns>null, but when overridden in a derived class, an <see cref="T:System.Object" /> that represents the value of the <see cref="T:Microsoft.SharePoint.SPFieldAttachments" /> object that has the <see cref="T:Microsoft.SharePoint.WebControls.AttachmentsField" /> object as its <see cref="P:Microsoft.SharePoint.SPFieldAttachments.FieldRenderingControl" /> property.</returns>
	public override object Value
	{
		get
		{
			return null;
		}
		set
		{
		}
	}

	/// <summary>Gets a value indicating whether the page, on loading, can set the initial focus to the <see cref="T:Microsoft.SharePoint.WebControls.AttachmentField" />. </summary>
	/// <returns>true if the page is allowed to set the initial focus to the <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" />; otherwise, false. </returns>
	protected override bool AllowFirstFocus => false;

	/// <summary>Creates the file-upload controls that the <see cref="T:Microsoft.SharePoint.WebControls.AttachmentsField" /> has as children. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (base.IsFieldValueCached)
		{
			base.CreateChildControls();
		}
		else
		{
			if (Field == null || base.List == null)
			{
				return;
			}
			base.CreateChildControls();
			if ((base.ControlMode != SPControlMode.Edit && base.ControlMode != SPControlMode.Display) || base.ItemId == 0)
			{
				return;
			}
			Literal literal = (Literal)TemplateContainer.FindControl("AttachmentsList");
			if (literal == null)
			{
				throw new ArgumentException(SPResource.GetString("InvalidControlTemplate", "AttachementsField"));
			}
			string bstrUrl = base.PageUri.ToString();
			string text = (string.IsNullOrEmpty(base.RecurrenceID) ? Convert.ToString(base.ItemId, CultureInfo.InvariantCulture) : base.RecurrenceID);
			int itemVersion = base.ItemContext.ItemVersion;
			if (itemVersion > 0)
			{
				Web.Request.SetVar(bstrUrl, "VersionNo", Convert.ToString(itemVersion, CultureInfo.InvariantCulture));
			}
			else
			{
				_ = (SPListItem)base.Item;
			}
			SPStringCallback sPStringCallback = new SPStringCallback();
			if (!base.InDesign)
			{
				if (SPUtility.IsExceptionID(text))
				{
					Web.Request.SetVar(bstrUrl, "ForceDisplayAttachments", SPUtility.GetID(text, SPUtility.SPItemIdType.MasterSeriesId));
				}
				else if (ListItem != null && ListItem.IsExceptionId)
				{
					Web.Request.SetVar(bstrUrl, "ForceDisplayAttachments", SPUtility.GetID(ListItem.RecurrenceID, SPUtility.SPItemIdType.MasterSeriesId));
				}
			}
			Web.Request.RenderColumn(bstrUrl, base.List.InternalName, Field.InternalName, DisplaySize, bRenderAsHtml: true, "ID", text, "FreeForm", "TRUE", "DisplayMode", SPUtility.ToString(base.ControlMode), sPStringCallback);
			literal.Text = sPStringCallback.StringResult;
			if (itemVersion > 0)
			{
				Web.Request.SetVar(bstrUrl, "VersionNo", null);
			}
		}
	}

	/// <summary>Adds all attachments to the list item's attachments collection. </summary>
	public override void UpdateFieldValueInItem()
	{
		if (base.List != null && ListItem != null && base.List.EnableAttachments && base.List.BaseType != SPBaseType.DocumentLibrary)
		{
			HttpFileCollection files = Context.Request.Files;
			string value = SPRequestParameterUtility.GetValue<string>(Context.Request, "attachmentsToBeRemovedFromServer", SPRequestParameterSource.Form);
			try
			{
				base.ItemContext.FormContext.AttachmentsModified = SPUtility.ProcessAttachmentUpload(base.List, ListItem, files, value);
			}
			catch (InvalidOperationException ex)
			{
				base.ItemContext.FormContext.NonFatalError = ex.Message;
			}
			if (base.ItemContext.FormContext.AttachmentsModified && Parent is FormField)
			{
				((FormField)Parent).OnValueChanged(EventArgs.Empty);
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.AttachmentsField" /> class. </summary>
	public AttachmentsField()
	{
	}
}

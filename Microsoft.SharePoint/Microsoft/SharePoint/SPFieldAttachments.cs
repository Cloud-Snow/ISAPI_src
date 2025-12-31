using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Represents a field that contains attachments.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldAttachments : SPField
{
	/// <summary>Gets the value type of the field when the field type has its own value type.    </summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public override Type FieldValueType => typeof(bool);

	/// <summary>Gets a preview value of field data for a design-time view of the field control in Display and Edit modes when there is no list item data that is associated with the field.</summary>
	/// <returns>An object that represents a preview value of field data.</returns>
	public override object PreviewValueTyped => false;

	/// <summary>Gets the field type control that is used to render the field.    </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new AttachmentsField();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Gets the mobile field type control that is used to render the field.    </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl FieldRenderingMobileControl => new Microsoft.SharePoint.MobileControls.SPMobileAttachmentsField();

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.Mobile.WebControls.SPMobileBaseFieldControl FieldRenderingMobileWebControl => new Microsoft.SharePoint.Mobile.WebControls.SPMobileAttachmentsField();

	internal override bool ShowInVersionHistoryDefault => false;

	public override string JSLink
	{
		get
		{
			string jSLink = base.JSLink;
			if (!string.IsNullOrEmpty(jSLink))
			{
				return jSLink;
			}
			if (GetType() == typeof(SPFieldAttachments))
			{
				return "clienttemplates.js";
			}
			return string.Empty;
		}
		set
		{
			base.JSLink = value;
		}
	}

	internal SPFieldAttachments(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}

	protected internal override bool HasValue(object value)
	{
		bool result = false;
		if (value != DBNull.Value && value != null && value is bool && (bool)value)
		{
			result = true;
		}
		return result;
	}

	/// <summary>Returns the field value as plain text.  </summary>
	/// <returns>A string that contains the value as plain text, for example, without HTML.</returns>
	/// <param name="value">An object that represents the value to convert.  </param>
	public override string GetFieldValueAsText(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		return ((bool)value).ToString();
	}

	internal override int Compare(string lhs, string rhs, params object[] argsRest)
	{
		int num = 0;
		if (string.IsNullOrEmpty(lhs) || string.IsNullOrEmpty(rhs))
		{
			if (!string.IsNullOrEmpty(lhs))
			{
				return 1;
			}
			if (!string.IsNullOrEmpty(rhs))
			{
				return -1;
			}
			return 0;
		}
		bool flag = (bool)GetFieldValue(lhs);
		bool value = (bool)GetFieldValue(rhs);
		return flag.CompareTo(value);
	}

	internal override bool IsOperationSupported(SPDataCompOp op)
	{
		if (op != SPDataCompOp.Eq && op != SPDataCompOp.Neq && op != SPDataCompOp.IsNull)
		{
			return op == SPDataCompOp.IsNotNull;
		}
		return true;
	}

	public override object GetFieldValueForClientRender(SPItem item, SPControlMode mode)
	{
		if (item == null || mode == SPControlMode.Invalid)
		{
			return string.Empty;
		}
		object obj = item[base.InternalName];
		if (mode == SPControlMode.New || obj == null || !(bool)obj)
		{
			return string.Empty;
		}
		if (!(item is SPListItem { Attachments: var attachments }))
		{
			return string.Empty;
		}
		if (attachments.Count == 0)
		{
			return string.Empty;
		}
		SPWeb parentWeb = base.ParentList.ParentWeb;
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		List<Dictionary<string, object>> list = new List<Dictionary<string, object>>();
		for (int i = 0; i < attachments.Count; i++)
		{
			SPAttachment attachmentByIndex = attachments.GetAttachmentByIndex(i);
			Dictionary<string, object> dictionary2 = new Dictionary<string, object>();
			string fileName = attachmentByIndex.FileName;
			string text = SPUtility.HtmlTransProgIdFromFileName(fileName);
			dictionary2["FileName"] = fileName;
			dictionary2["FileTypeProgId"] = text;
			dictionary2["AttachmentId"] = attachmentByIndex.ROWID.ToString("B");
			parentWeb.Request.GetServerFileRedirect(parentWeb.Site.CompatibilityLevel, text, attachments.ServerRelativeUrlPrefix + fileName, parentWeb.Url, bForHtmlRender: true, -1, parentWeb.Site.WebApplication.UseClaimsAuthentication, Guid.Empty, out var pbstrServerFileRedirect);
			dictionary2["RedirectUrl"] = pbstrServerFileRedirect;
			list.Add(dictionary2);
		}
		dictionary["Attachments"] = list;
		dictionary["UrlPrefix"] = attachments.UrlPrefix;
		return dictionary;
	}
}

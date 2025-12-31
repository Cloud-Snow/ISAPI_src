using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders, on a mobile page, a field that holds a file. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileFileField : SPMobileBaseFieldControl
{
	private SPMobileTextBox m_TextBoxControl;

	protected override string TextLengthLimitKey => "mobile_filefieldtextlimit";

	/// <summary>Gets the field that the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFileField" /> control is rendering. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldFile" /> that represents the field that is being rendered. </returns>
	public SPFieldFile FileField => Field as SPFieldFile;

	/// <summary>Gets or sets the text of the field. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the text of the field. </returns>
	public string Text
	{
		get
		{
			return TextBoxControl.Text;
		}
		set
		{
			TextBoxControl.Text = value;
		}
	}

	/// <summary>Gets the value in the UI of the control. </summary>
	/// <returns>A <see cref="T:System.Object" />, specifically, a <see cref="T:System.String" />, that represents the value of the field in the UI. If a user has changed this value but not saved the change, then it will not be the same as the actual value of the underlying <see cref="T:Microsoft.SharePoint.SPFieldFile" /> object that the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFileField" /> is rendering. <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileBaseTextField.ItemFieldValue" /> represents the actual current value of the <see cref="T:Microsoft.SharePoint.SPFieldFile" /> object.</returns>
	public override object Value
	{
		get
		{
			if (!IsFolderItem())
			{
				return base.Value;
			}
			return Text;
		}
	}

	internal SPMobileTextBox TextBoxControl
	{
		get
		{
			if (m_TextBoxControl == null)
			{
				m_TextBoxControl = new SPMobileTextBox();
				m_TextBoxControl.ID = Field.InternalName + "_TextBox";
				m_TextBoxControl.MaxLength = SPGlobal.iMaxLengthOfFileNameNoSuffix;
			}
			return m_TextBoxControl;
		}
	}

	protected override MobileControl CreateControlForEdit()
	{
		if (!IsFolderItem())
		{
			return base.CreateControlForEdit();
		}
		MobileControl result = null;
		if (Item != null && Field != null)
		{
			if (NeedEllipsisRendering)
			{
				result = CreateControlForDisplay();
			}
			else
			{
				if (!Page.IsPostBack)
				{
					TextBoxControl.Text = Field.GetFieldValueForEdit(ItemFieldValue);
				}
				result = TextBoxControl;
			}
		}
		return result;
	}

	/// <summary>Saves <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl.PostValue" /> as the new value of the <see cref="T:Microsoft.SharePoint.SPFieldFile" /> object that the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFileField" /> is rendering. </summary>
	/// <returns>In this override, returns an <see cref="T:System.Boolean" /> as a success indicator; specifically, false if <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl.ReadOnly" /> is true; otherwise, true.</returns>
	public override bool TrySaveFieldValue()
	{
		if (!ReadOnly)
		{
			ListItem[InternalName] = PostValue;
			if (IsFolderItem())
			{
				ListItem["Title"] = PostValue;
			}
			return true;
		}
		return false;
	}

	protected override MobileControl CreateControlAsLink()
	{
		if (!IsFolderItem() && !IsFileItem())
		{
			LiteralText literalText = new LiteralText();
			literalText.BreakAfter = true;
			return literalText;
		}
		Link targetLink = base.FileItemNavigation;
		if (targetLink == null)
		{
			targetLink = base.FolderItemNavigation;
		}
		if (targetLink != null)
		{
			SPMobileUtility.ApplyEllipsisRenderingOnText(ref targetLink, TextLengthLimit);
			return targetLink;
		}
		return base.CreateControlAsLink();
	}

	protected override bool NeedLinkRendering()
	{
		return true;
	}

	protected override MobileControl CreateControlForSimpleView()
	{
		Link targetLink = base.FileItemNavigation ?? base.FolderItemNavigation;
		if (NeedEllipsisRendering)
		{
			SPMobileUtility.ApplyEllipsisRenderingOnText(ref targetLink, TextLengthLimit);
		}
		if (!string.IsNullOrEmpty(targetLink.NavigateUrl))
		{
			targetLink.NavigateUrl = SPMobileUtility.TryAppendFilterQueryStringsFromCurrentUrl(targetLink.NavigateUrl);
		}
		return targetLink;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFileField" /> class. </summary>
	public SPMobileFileField()
	{
	}
}

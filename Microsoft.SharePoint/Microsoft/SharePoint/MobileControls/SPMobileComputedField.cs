using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders, on a mobile page, a field whose value is computed at run time. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileComputedField : SPMobileBaseTextField
{
	private List<string> m_linkFileFieldNames = new List<string> { "LinkFilename", "LinkFilenameNoMenu", "NameOrTitle" };

	private List<string> m_folderFieldNames = new List<string> { "LinkDiscussionTitle", "PersonViewMinimal", "BodyAndMore" };

	/// <summary>Gets a value indicating whether the field is read-only. </summary>
	/// <returns>true if the field is read-only; otherwise, false. </returns>
	public override bool ReadOnly => true;

	/// <summary>Gets the field that the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComputedField" /> control is rendering. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldComputed" /> that represents the field that is being rendered. </returns>
	protected virtual SPFieldComputed ComputedField => Field as SPFieldComputed;

	/// <summary>Gets a string that can be used to look up (in the mobile web.config file) the mobile rendering limit of the field. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the lookup key that is used to look up the rendering limit of the field. </returns>
	protected override string TextLengthLimitKey => "mobile_singlelinetextfieldtextlimit";

	internal override bool IsViewFilterField => SPMobileUtility.IsSupportedComputedField(Field);

	/// <summary>Gets the URL field of the current list item. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldUrl" /> object that represents the URL field of the list item that contains the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComputedField" /> object. </returns>
	[Obsolete("This property is not used within SPMobileComputedField anymore.")]
	protected virtual SPFieldUrl ReferenceUrlField
	{
		get
		{
			if (Field == null || Field.FieldReferences == null)
			{
				return null;
			}
			string text = "URL";
			IList fieldReferences = Field.FieldReferences;
			if (fieldReferences == null || !fieldReferences.Contains(text))
			{
				return null;
			}
			return ListItem.Fields.GetFieldByInternalName(text) as SPFieldUrl;
		}
	}

	/// <summary>Gets the value of the URL field of the current list item. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldUrlValue" /> object that represents the value of the URL field of the list item that contains the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComputedField" /> object. </returns>
	[Obsolete("This property is not used within SPMobileComputedField anymore.")]
	protected virtual SPFieldUrlValue ReferenceUrlFieldValue
	{
		get
		{
			SPFieldUrlValue result = null;
			if (ReferenceUrlField != null)
			{
				string internalName = ReferenceUrlField.InternalName;
				string value = ListItem.GetValue(internalName, bThrowException: false) as string;
				if (!string.IsNullOrEmpty(value))
				{
					object fieldValue = ReferenceUrlField.GetFieldValue(value);
					result = fieldValue as SPFieldUrlValue;
				}
			}
			return result;
		}
	}

	protected Link CreateUrlwMenuLink(int textLimit)
	{
		string fieldValueAsText = ComputedField.GetFieldValueAsText(ItemFieldValue);
		if (string.IsNullOrEmpty(fieldValueAsText))
		{
			return null;
		}
		SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(fieldValueAsText);
		LinkControl.Text = SPMobileUtility.GetEllipsisString(sPFieldUrlValue.Description, textLimit);
		string url = SPMobileUtility.EncodePathAndQueryStrings(sPFieldUrlValue.Url);
		LinkControl.NavigateUrl = SPMobileUtility.TryAppendMobileQueryString(url, redirectToMobilePage: true);
		return LinkControl;
	}

	protected override MobileControl CreateControlForSimpleView()
	{
		Link targetLink = null;
		if (InternalName.Equals("URLwMenu"))
		{
			targetLink = CreateUrlwMenuLink(0);
		}
		else if (InternalName.Equals("LinkFilename") || InternalName.Equals("LinkFilenameNoMenu") || InternalName.Equals("NameOrTitle"))
		{
			targetLink = base.FileItemNavigation ?? base.FolderItemNavigation;
		}
		if (targetLink == null)
		{
			return base.CreateControlForSimpleView();
		}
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

	/// <summary>Creates a link to a child folder of the current list. </summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.MobileControl" /> (specifically, a <see cref="T:System.Web.UI.MobileControls.Link" />) that renders a link to a child folder.</returns>
	protected override MobileControl CreateControlAsLink()
	{
		if (ComputedField.InternalName.Equals("URLwMenu"))
		{
			return CreateUrlwMenuLink(TextLengthLimit);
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

	/// <summary>Creates, when the current list item is a folder, a link to the contents of the folder. </summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.MobileControl" /> (specifically, a <see cref="T:System.Web.UI.MobileControls.Link" />) that renders a link to the folder.</returns>
	[Obsolete("Use SPMobileUtility.CreateFolderNavigation instead.")]
	protected virtual MobileControl CreateFolderNavigation()
	{
		MobileControl result = null;
		string text = Convert.ToString(ListItem["FileLeafRef"], CultureInfo.InvariantCulture);
		SPFolder sPFolder = null;
		SPFolder currentFolder = MobileContext.CurrentFolder;
		if (currentFolder != null && currentFolder.SubFolders != null && currentFolder.SubFolders.Count > 0)
		{
			foreach (SPFolder subFolder in currentFolder.SubFolders)
			{
				if (subFolder.Name == text)
				{
					sPFolder = subFolder;
					break;
				}
			}
		}
		if (sPFolder != null)
		{
			if (NeedEllipsisRendering)
			{
				text = GetEllipsisString(text);
			}
			LinkControl.Text = text;
			LinkControl.NavigateUrl = SPMobileUtility.GetViewUrl(List, View, sPFolder);
			result = LinkControl;
		}
		return result;
	}

	/// <summary>Gets a value indicating whether the specified field is a link folder item.</summary>
	/// <returns>true if the field is a link folder item; otherwise, false. </returns>
	protected override bool NeedLinkRendering()
	{
		if (IsFileItem())
		{
			return m_linkFileFieldNames.Contains(InternalName);
		}
		if (IsFolderItem())
		{
			return !IsNonLinkFolderItem(Field);
		}
		return InternalName.Equals("URLwMenu");
	}

	/// <summary>Gets a value indicating whether the specified field is one of three types of computed fields.</summary>
	/// <returns>true if <paramref name="field" />.<see cref="T:Microsoft.SharePoint.SPField.InternalName" /> contains any of "LinkDiscussionTitle", "PersonViewMinimal", or "BodyAndMore"; otherwise false.</returns>
	/// <param name="field">A <see cref="T:Microsoft.SharePoint.SPField" /> whose <see cref="T:Microsoft.SharePoint.SPField.InternalName" /> is inspected.</param>
	protected virtual bool IsNonLinkFolderItem(SPField field)
	{
		if (field == null)
		{
			throw new ArgumentNullException("field");
		}
		return m_folderFieldNames.Contains(field.InternalName);
	}

	/// <summary>Returns a description of <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComputedField.ReferenceUrlField" /> as a <see cref="T:System.Web.UI.Label" /> control. </summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.MobileControl" /> (specifically, a <see cref="T:System.Web.UI.Label" />,) that holds a description of the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComputedField.ReferenceUrlField" /> field. </returns>
	[Obsolete("Use SPMobileComputedField.CreateUrlwMenuLink instead.")]
	protected virtual MobileControl CreateUrlwMenuLabel()
	{
		MobileControl result = null;
		if (ReferenceUrlField != null && ReferenceUrlFieldValue != null)
		{
			string description = ReferenceUrlFieldValue.Description;
			int textLengthLimit = TextLengthLimit;
			LabelControl.Text = SPMobileUtility.GetEllipsisString(description, textLengthLimit);
			result = LabelControl;
		}
		return result;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComputedField" /> class. </summary>
	public SPMobileComputedField()
	{
	}
}

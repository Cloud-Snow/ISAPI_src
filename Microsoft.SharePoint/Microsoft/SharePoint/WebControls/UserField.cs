using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Renders a field that represents a set of one or more users or groups on a form page (not a list view page) by using a <see cref="T:Microsoft.SharePoint.WebControls.PeopleEditor" /> child control. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserField : BaseFieldControl
{
	private PeopleEditor m_peopleEditor;

	private HtmlInputHidden m_hiddenFieldValue;

	private SPGroup m_group;

	private bool m_noCAML;

	private string m_cssClass;

	private bool augmentEntitiesFromUserInfo;

	private string DesignTimeHtml = "\r\n<table class='ms-usereditor' cellspacing='0' cellpadding='0' border='0'>\r\n    <tr>\r\n        <td width='90%'>\r\n            <input type='text' class='ms-input' size='55' value='{0}'/>\r\n        </td>\r\n        <td>\r\n            <input type='image' name='checkNames' src='/" + SPUtility.ContextLayoutsFolder + "/images/checknames.png' />\r\n        </td>\r\n        <td>\r\n            <input type='image' name='browse' id='browse' src='/" + SPUtility.ContextLayoutsFolder + "/images/addressbook.gif' />\r\n        </td>\r\n    </tr>\r\n    <tr><td colspan='3' class='ms-descriptiontext'>{1}</td></tr>\r\n</table>\r\n";

	/// <summary>Gets the name of the default rendering template for <see cref="T:Microsoft.SharePoint.WebControls.UserField" /> controls. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template in an .ascx file in the folder C:\program files\common files\microsoft shared\web server extensions\12\template\controltemplates. </returns>
	protected override string DefaultTemplateName => "UserField";

	/// <summary>Gets or sets the styling class in a cascading style sheet (CSS) file that controls the font family, font size, and possibly other aspects of how the field is rendered. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the CSS class. </returns>
	public override string CssClass
	{
		get
		{
			if (m_cssClass == null)
			{
				if (base.IsInInlineEditMode)
				{
					m_cssClass = "ms-usereditorinline";
				}
				else
				{
					m_cssClass = "ms-usereditor";
				}
			}
			return m_cssClass;
		}
		set
		{
			m_cssClass = value;
		}
	}

	public bool NoCAML
	{
		get
		{
			return m_noCAML;
		}
		set
		{
			m_noCAML = value;
		}
	}

	private bool DoesUserHavePermissionToUsePeopleEditor
	{
		get
		{
			if (Web.DoesUserHavePermissions(SPBasePermissions.BrowseUserInfo))
			{
				if (m_group != null)
				{
					return m_group.CanCurrentUserViewMembership;
				}
				return true;
			}
			return false;
		}
	}

	public bool AugmentEntitiesFromUserInfo
	{
		get
		{
			if (m_peopleEditor == null)
			{
				return augmentEntitiesFromUserInfo;
			}
			return m_peopleEditor.AugmentEntitiesFromUserInfo;
		}
		set
		{
			if (m_peopleEditor == null)
			{
				augmentEntitiesFromUserInfo = value;
			}
			else
			{
				m_peopleEditor.AugmentEntitiesFromUserInfo = value;
			}
		}
	}

	/// <summary>Gets or sets the status of the value of the <see cref="T:Microsoft.SharePoint.WebControls.UserField" /> control in the UI. </summary>
	/// <returns>A <see cref="T:System.String" /> (cast to <see cref="T:System.Object" />) that represents the value of the <see cref="T:Microsoft.SharePoint.WebControls.UserField" /> control in the UI, which is not necessarily its value in the Windows SharePoint Services 3.0 database until <see cref="M:Microsoft.SharePoint.WebControls.BaseFieldControl.UpdateFieldValueInItem" /> is called. The <see cref="T:System.String" /> has the following form. User_or_Group_ID;#User_or_Group_Name[;#User_or_Group_ID;#User_or_Group_Name ...]The User_or_Group_ID is the ID number of the user or group on the site. The User_or_Group_Name is the name of the user or group. An example of this kind of <see cref="T:System.String" /> is 145;#BobR;#11;#Sally.</returns>
	public override object Value
	{
		get
		{
			EnsureChildControls();
			if (base.ControlMode == SPControlMode.Display)
			{
				return ItemFieldValue;
			}
			if (!DoesUserHavePermissionToUsePeopleEditor)
			{
				return m_hiddenFieldValue.Value;
			}
			string result = "";
			if (Page.IsPostBack)
			{
				m_peopleEditor.Validate();
			}
			ArrayList resolvedEntities = m_peopleEditor.ResolvedEntities;
			if (resolvedEntities.Count > 0)
			{
				SPFieldUser sPFieldUser = (SPFieldUser)Field;
				if (!sPFieldUser.AllowMultipleValues)
				{
					PickerEntity pickerEntity = (PickerEntity)resolvedEntities[0];
					string text = pickerEntity.EntityData[PeopleEditor.PeopleInfo.SPUserId] as string;
					string text2 = pickerEntity.EntityData[PeopleEditor.PeopleInfo.SPGroupId] as string;
					result = ((!string.IsNullOrEmpty(text)) ? text : (string.IsNullOrEmpty(text2) ? ("-1;#" + pickerEntity.Key) : text2));
				}
				else
				{
					List<string> list = new List<string>();
					foreach (PickerEntity item2 in resolvedEntities)
					{
						string item = "-1";
						string text3 = item2.EntityData[PeopleEditor.PeopleInfo.SPUserId] as string;
						string text4 = item2.EntityData[PeopleEditor.PeopleInfo.SPGroupId] as string;
						if (!string.IsNullOrEmpty(text3))
						{
							item = text3;
						}
						else if (!string.IsNullOrEmpty(text4))
						{
							item = text4;
						}
						list.Add(item);
						list.Add(item2.Key);
					}
					result = SPUtility.ConvertMultiColumnValueToString(list, bAddLeadingTailingDelimiter: false);
				}
			}
			return result;
		}
		set
		{
			EnsureChildControls();
			SPFieldUser sPFieldUser = (SPFieldUser)Field;
			SPFieldUserValue sPFieldUserValue = null;
			SPFieldUserValueCollection sPFieldUserValueCollection = null;
			List<int> list = new List<int>();
			if (!sPFieldUser.AllowMultipleValues)
			{
				sPFieldUserValue = value as SPFieldUserValue;
				if (sPFieldUserValue == null && value is string fieldValue)
				{
					sPFieldUserValue = new SPFieldUserValue(Web, fieldValue);
				}
				if (sPFieldUserValue != null)
				{
					list.Add(sPFieldUserValue.LookupId);
					m_hiddenFieldValue.Value = sPFieldUserValue.ToString();
				}
			}
			else
			{
				sPFieldUserValueCollection = value as SPFieldUserValueCollection;
				if (sPFieldUserValueCollection == null && value is string fieldValue2)
				{
					sPFieldUserValueCollection = new SPFieldUserValueCollection(Web, fieldValue2);
				}
				if (sPFieldUserValueCollection != null)
				{
					foreach (SPFieldUserValue item in sPFieldUserValueCollection)
					{
						list.Add(item.LookupId);
					}
					m_hiddenFieldValue.Value = sPFieldUserValueCollection.ToString();
				}
			}
			if (!DoesUserHavePermissionToUsePeopleEditor)
			{
				return;
			}
			IDictionary<int, SPPrincipalInfo> principalInfoByIds = SPUtility.GetPrincipalInfoByIds(Web, list);
			ArrayList arrayList = new ArrayList();
			foreach (int item2 in list)
			{
				if (principalInfoByIds.ContainsKey(item2))
				{
					SPPrincipalInfo principal = principalInfoByIds[item2];
					PickerEntity pickerEntity = PeopleEditor.ConvertPrincipalInfoToPickerEntity(principal);
					pickerEntity.IsResolved = true;
					arrayList.Add(pickerEntity);
				}
			}
			if (list.Count != arrayList.Count)
			{
				PickerEntity pickerEntity2 = null;
				if (sPFieldUserValue != null && sPFieldUserValue.LookupValue != null)
				{
					pickerEntity2 = new PickerEntity();
					pickerEntity2.Key = sPFieldUserValue.LookupValue;
					arrayList.Add(pickerEntity2);
				}
				else if (sPFieldUserValueCollection != null)
				{
					foreach (SPFieldUserValue item3 in sPFieldUserValueCollection)
					{
						if (!principalInfoByIds.ContainsKey(item3.LookupId) && item3.LookupValue != null)
						{
							pickerEntity2 = new PickerEntity();
							pickerEntity2.Key = item3.LookupValue;
							arrayList.Add(pickerEntity2);
						}
					}
				}
			}
			if (arrayList.Count > 0)
			{
				m_peopleEditor.UpdateEntities(arrayList);
			}
		}
	}

	internal PeopleEditor PeoplePicker => m_peopleEditor;

	internal string DisplayText
	{
		get
		{
			if (m_peopleEditor != null)
			{
				StringBuilder stringBuilder = new StringBuilder();
				bool flag = true;
				foreach (PickerEntity resolvedEntity in m_peopleEditor.ResolvedEntities)
				{
					if (!flag)
					{
						stringBuilder.Append("; ");
					}
					else
					{
						flag = false;
					}
					stringBuilder.Append(resolvedEntity.DisplayText);
				}
				return stringBuilder.ToString();
			}
			return string.Empty;
		}
	}

	/// <summary>Verifies that the child controls of the <see cref="T:Microsoft.SharePoint.WebControls.UserField" /> have been created. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Focus()
	{
		if (!base.InDesign)
		{
			EnsureChildControls();
		}
	}

	/// <summary>Creates the <see cref="T:Microsoft.SharePoint.WebControls.PeopleEditor" /> control that is the child of <see cref="T:Microsoft.SharePoint.WebControls.UserField" />.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (base.IsFieldValueCached)
		{
			base.CreateChildControls();
		}
		else
		{
			if (Field == null)
			{
				return;
			}
			base.CreateChildControls();
			if (base.ControlMode != SPControlMode.Display)
			{
				m_hiddenFieldValue = (HtmlInputHidden)TemplateContainer.FindControl("HiddenUserFieldValue");
				m_peopleEditor = (PeopleEditor)TemplateContainer.FindControl("UserField");
				if (m_peopleEditor == null)
				{
					throw new ArgumentException(SPResource.GetString("InvalidControlTemplate", "UserField"));
				}
				m_peopleEditor.AugmentEntitiesFromUserInfo = augmentEntitiesFromUserInfo;
				m_peopleEditor.TabIndex = TabIndex;
				m_peopleEditor.CssClass = CssClass;
				m_peopleEditor.ValidatorEnabled = true;
				m_peopleEditor.Rows = 1;
				SPFieldUser sPFieldUser = (SPFieldUser)Field;
				m_peopleEditor.MultiSelect = sPFieldUser.AllowMultipleValues;
				if (string.IsNullOrEmpty(Field.Description) && sPFieldUser.AllowMultipleValues)
				{
					m_peopleEditor.InputDescription = SPResource.GetString("MultiUserFieldDefaultDescription");
				}
				else
				{
					m_peopleEditor.InputDescription = Field.Description;
				}
				m_peopleEditor.AllowEmpty = !sPFieldUser.Required;
				string text = null;
				m_group = sPFieldUser.SelectionGroupObject;
				if (m_group != null)
				{
					text = m_group.Name;
				}
				if (!string.IsNullOrEmpty(text))
				{
					m_peopleEditor.SharePointGroup = text;
				}
				m_peopleEditor.SelectionSet = sPFieldUser.PrincipalAccountType;
				m_peopleEditor.ValidateResolvedEntity = false;
			}
		}
	}

	/// <summary>Renders the <see cref="T:Microsoft.SharePoint.WebControls.UserField" /> into HTML.</summary>
	/// <param name="output">The object that writes the HTML that is to be rendered.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		if (base.InDesign && base.ControlMode != SPControlMode.Display)
		{
			StringBuilder stringBuilder = new StringBuilder();
			if (m_peopleEditor != null)
			{
				foreach (PickerEntity resolvedEntity in m_peopleEditor.ResolvedEntities)
				{
					if (stringBuilder.Length > 0)
					{
						stringBuilder.Append(m_peopleEditor.EntitySeparator);
					}
					stringBuilder.Append(resolvedEntity.DisplayText);
				}
			}
			string value = string.Format(CultureInfo.InvariantCulture, DesignTimeHtml, new object[2]
			{
				SPHttpUtility.HtmlEncode(stringBuilder.ToString()),
				SPHttpUtility.HtmlEncode(Field.Description)
			});
			output.Write(value);
		}
		else
		{
			SPFieldUser sPFieldUser = Field as SPFieldUser;
			if (m_noCAML && SPUtility.IsCompatibilityLevel15Up && sPFieldUser != null)
			{
				output.Write(sPFieldUser.GetFieldValueAsHtml(Value));
			}
			else
			{
				base.Render(output);
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.UserField" /> class. </summary>
	public UserField()
	{
	}
}

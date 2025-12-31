using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditConnectionFilters : ProfileAdminPage
{
	protected PageLevelError PageLevelError1;

	protected InputFormButtonAtBottom btnOK;

	protected InputFormButtonAtBottom btnCancel;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbAllApplyUsers;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbAnyApplyUsers;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbAllApplyGroups;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbAnyApplyGroups;

	protected SPGridView gridViewUsers;

	protected SPGridView gridViewGroups;

	private DirectoryServiceConnection m_connection;

	private string m_strUserObjectType;

	private string m_strGroupObjectType;

	private List<FilterSetCondition> m_userFilterSet;

	private List<FilterSetCondition> m_groupFilterSet;

	protected InputFormDropDownList ddNewUserFilterAttribute;

	protected InputFormDropDownList ddNewUserFilterOperator;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtNewUserFilterValue;

	protected InputFormButton btnAddUserFilter;

	protected InputFormDropDownList ddNewGroupFilterAttribute;

	protected InputFormDropDownList ddNewGroupFilterOperator;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtNewGroupFilterValue;

	protected InputFormButton btnAddGroupFilter;

	private List<DSMLAttribute> m_userAttributeList;

	private List<DSMLAttribute> m_groupAttributeList;

	private bool m_fIsUserAttributeNumeric;

	private bool m_fIsGroupAttributeNumeric;

	private string SerializedUserFilterSets
	{
		get
		{
			if (ViewState["UserFilterSets"] == null)
			{
				SerializedUserFilterSets = string.Empty;
			}
			return (string)ViewState["UserFilterSets"];
		}
		set
		{
			ViewState["UserFilterSets"] = value;
		}
	}

	private string SerializedGroupFilterSets
	{
		get
		{
			if (ViewState["GroupFilterSets"] == null)
			{
				SerializedUserFilterSets = string.Empty;
			}
			return (string)ViewState["GroupFilterSets"];
		}
		set
		{
			ViewState["GroupFilterSets"] = value;
		}
	}

	public EditConnectionFilters()
	{
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		btnOK.Click += ButtonOK_Click;
		btnCancel.Click += ButtonCancel_Click;
		btnAddUserFilter.Click += ButtonNewUserFilter_Click;
		btnAddGroupFilter.Click += ButtonNewGroupFilter_Click;
		ddNewUserFilterAttribute.SelectedIndexChanged += UserAttributeSelection_Changed;
		ddNewGroupFilterAttribute.SelectedIndexChanged += GroupAttributeSelection_Changed;
		gridViewUsers.RowDeleting += RemoveUserFilter_Click;
		gridViewGroups.RowDeleting += RemoveGroupFilter_Click;
		string value = SPRequestParameterUtility.GetValue<string>(base.Request, "dn");
		if (value == null || value.Trim().Length == 0)
		{
			return;
		}
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			UserProfileConfigManager userProfileConfigManager = new UserProfileConfigManager(ProfileAdminPage.CurrentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
			ConnectionManager connectionManager = userProfileConfigManager.ConnectionManager;
			Connection connection = connectionManager[value];
			m_connection = connection as DirectoryServiceConnection;
			if (m_connection == null)
			{
				return;
			}
			m_strUserObjectType = "user";
			m_strGroupObjectType = "group";
			switch (m_connection.Type)
			{
			default:
				return;
			case ConnectionType.ActiveDirectory:
			case ConnectionType.ActiveDirectoryLogon:
			case ConnectionType.ActiveDirectoryResource:
				m_strUserObjectType = "user";
				m_strGroupObjectType = "group";
				break;
			case ConnectionType.LdapEdirectory:
			case ConnectionType.LdapIBMDirectoryServer:
			case ConnectionType.LdapIPlanet:
				m_strUserObjectType = "inetOrgPerson";
				m_strGroupObjectType = "group";
				break;
			case ConnectionType.BusinessDataCatalog:
				return;
			}
			_MakeSupportedAttributeLists();
			if (!Page.IsPostBack)
			{
				rbAllApplyUsers.Checked = true;
				rbAllApplyGroups.Checked = true;
				_FillFilterSetsInfo();
				_FillConnectionAttributesAndOperators(gridViewUsers);
				_FillConnectionAttributesAndOperators(gridViewGroups);
			}
			else
			{
				m_userFilterSet = FilterSet.DeserializeConditionSets(SerializedUserFilterSets);
				m_groupFilterSet = FilterSet.DeserializeConditionSets(SerializedGroupFilterSets);
			}
			_FillExistingFilterTables();
			m_fIsUserAttributeNumeric = IsSelectedAttributeNumeric(ddNewUserFilterAttribute, m_userAttributeList);
			m_fIsGroupAttributeNumeric = IsSelectedAttributeNumeric(ddNewGroupFilterAttribute, m_groupAttributeList);
			ProcessUserOperatorSelection();
			ProcessGroupOperatorSelection();
		}
		base.OnLoad(e);
	}

	private void _MakeSupportedAttributeLists()
	{
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			m_userAttributeList = new List<DSMLAttribute>();
			m_groupAttributeList = new List<DSMLAttribute>();
			if (m_connection != null)
			{
				DSML dSML = m_connection.DSML;
				_MakeSupportedAttributeList(dSML, ref m_userAttributeList, m_strUserObjectType);
				_MakeSupportedAttributeList(dSML, ref m_groupAttributeList, m_strGroupObjectType);
			}
		}
	}

	private void _MakeSupportedAttributeList(DSML dsml, ref List<DSMLAttribute> attributeList, string cdObjectClass)
	{
		if (m_connection == null || attributeList == null || dsml == null)
		{
			return;
		}
		attributeList.Clear();
		DSMLObject dSMLObject = dsml.FindObjectDefinition(cdObjectClass);
		if (dSMLObject == null || dSMLObject.AllAttributes.Count == 0)
		{
			return;
		}
		foreach (KeyValuePair<string, bool> allAttribute in dSMLObject.AllAttributes)
		{
			DSMLAttribute dSMLAttribute = dsml.FindAttributeDefinitionById(allAttribute.Key);
			if (dSMLAttribute == null)
			{
				continue;
			}
			try
			{
				switch (dSMLAttribute.Syntax)
				{
				case DSMLSyntax.String:
				case DSMLSyntax.DN:
				case DSMLSyntax.Boolean:
				case DSMLSyntax.Integer:
				case DSMLSyntax.OctetString:
				case DSMLSyntax.Date:
				case DSMLSyntax.IA5String:
				case DSMLSyntax.NumericString:
				case DSMLSyntax.UTCTime:
				case DSMLSyntax.CaseIgnoreString:
				case DSMLSyntax.LargeInteger:
					attributeList.Add(dSMLAttribute);
					break;
				case DSMLSyntax.Binary:
					break;
				}
			}
			catch (Exception)
			{
				ULS.SendTraceTag(1667642166u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "EditConnectionFilters::_MakeSupportedAttributeList threw Syntax Exception for attribute {0} with Syntax {1} ", dSMLAttribute.Name, dSMLAttribute.SyntaxOID);
			}
		}
	}

	private void _FillFilterSetsInfo()
	{
		if (m_connection == null)
		{
			return;
		}
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			List<FilterSet> exclusionFilters = m_connection.GetExclusionFilters();
			bool fIsAndCondtions = true;
			m_userFilterSet = FilterSet.GetConditionSets(exclusionFilters, m_strUserObjectType, ref fIsAndCondtions);
			SerializedUserFilterSets = FilterSet.SerializeConditionSets(m_userFilterSet);
			if (fIsAndCondtions)
			{
				rbAllApplyUsers.Checked = true;
			}
			else
			{
				rbAnyApplyUsers.Checked = true;
			}
			fIsAndCondtions = true;
			m_groupFilterSet = FilterSet.GetConditionSets(exclusionFilters, m_strGroupObjectType, ref fIsAndCondtions);
			SerializedGroupFilterSets = FilterSet.SerializeConditionSets(m_groupFilterSet);
			if (fIsAndCondtions)
			{
				rbAllApplyGroups.Checked = true;
			}
			else
			{
				rbAnyApplyGroups.Checked = true;
			}
		}
	}

	private void _FillExistingFilterTables()
	{
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			_FillConnectionExclusionFilterInfo(gridViewUsers, m_userFilterSet);
			_FillConnectionExclusionFilterInfo(gridViewGroups, m_groupFilterSet);
			SerializedUserFilterSets = FilterSet.SerializeConditionSets(m_userFilterSet);
			SerializedGroupFilterSets = FilterSet.SerializeConditionSets(m_groupFilterSet);
		}
	}

	private void RegisterJavascript()
	{
		string script = "\r\n\t\tfunction OnUserFilterOperatorChange()\r\n\t\t{\r\n\t\t    ddNewUserFilterOperator = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ddNewUserFilterOperator.ClientID) + "');\r\n\t\t    txtNewUserFilterValue = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtNewUserFilterValue.ClientID) + "');\r\n\t\t    if( (ddNewUserFilterOperator.value == 'Is_present') || (ddNewUserFilterOperator.value == 'Is_not_present') \r\n\t\t        || (ddNewUserFilterOperator.value == 'True') || (ddNewUserFilterOperator.value == 'False') )\r\n\t\t    {\r\n\t\t        txtNewUserFilterValue.disabled = true;\r\n\t\t    }\r\n\t\t    else\r\n\t\t    {\r\n\t\t        txtNewUserFilterValue.disabled = false;\r\n\t\t    }\r\n    \t    \r\n\t\t    return true;\r\n\t\t}\r\n\r\n\t\tfunction OnGroupFilterOperatorChange()\r\n\t\t{\r\n\t\t    ddNewGroupFilterOperator = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ddNewGroupFilterOperator.ClientID) + "');\r\n\t\t    txtNewGroupFilterValue = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtNewGroupFilterValue.ClientID) + "');\r\n\t\t    if( (ddNewGroupFilterOperator.value == 'Is_present') || (ddNewGroupFilterOperator.value == 'Is_not_present') \r\n\t\t        ||(ddNewGroupFilterOperator.value == 'True') || (ddNewGroupFilterOperator.value == 'False') )\r\n\t\t    {\r\n\t\t        txtNewGroupFilterValue.disabled = true;\r\n\t\t    }\r\n\t\t    else\r\n\t\t    {\r\n\t\t        txtNewGroupFilterValue.disabled = false;\r\n\t\t    }\r\n    \t    \r\n\t\t    return true;\r\n\t\t}\r\n";
		SPPageContentManager.RegisterStartupScript(Page, GetType(), "__PageScript__", script);
	}

	protected override void OnPreRender(EventArgs e)
	{
		RegisterJavascript();
		base.OnPreRender(e);
	}

	protected override bool CheckForProfileSynchronizationRunning()
	{
		return true;
	}

	protected override bool CheckForExternalProfileSynchronization()
	{
		return true;
	}

	protected override bool CheckForSyncServiceRunning()
	{
		return true;
	}

	protected override bool CheckForNoILMUsed()
	{
		return true;
	}

	private void ButtonOK_Click(object sender, EventArgs e)
	{
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			if (m_connection != null)
			{
				List<FilterSet> list = new List<FilterSet>();
				FilterSet filterSet = null;
				filterSet = ((!rbAllApplyUsers.Checked) ? FilterSet.GenerateFilterSetforOrConditions(m_userFilterSet, m_strUserObjectType) : FilterSet.GenerateFilterSetforAndConditions(m_userFilterSet, m_strUserObjectType));
				FilterSet filterSet2 = null;
				filterSet2 = ((!rbAllApplyGroups.Checked) ? FilterSet.GenerateFilterSetforOrConditions(m_groupFilterSet, m_strGroupObjectType) : FilterSet.GenerateFilterSetforAndConditions(m_groupFilterSet, m_strGroupObjectType));
				if (FilterSet.IsFilterSetValid(filterSet))
				{
					list.Add(filterSet);
				}
				if (FilterSet.IsFilterSetValid(filterSet2))
				{
					list.Add(filterSet2);
				}
				if (list != null && list.Count > 0)
				{
					m_connection.SetExclusionFilters(list);
				}
			}
		}
		RedirectToManageConnectionsPage();
	}

	private void ButtonCancel_Click(object sender, EventArgs e)
	{
		RedirectToManageConnectionsPage();
	}

	private static void RedirectToManageConnectionsPage()
	{
		string strFileName = "MgrDSServer.aspx?" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", ProfileAdminPage.CurrentApplication.Id.ToString());
		SPUtility.Redirect(ResourceFilePath.LayoutsPageUrlWithSubWebAndTenantCheck(strFileName), SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	private void ButtonNewUserFilter_Click(object sender, EventArgs e)
	{
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			FilterSetCondition filterSetCondition = new FilterSetCondition();
			filterSetCondition.CDAttribute = ddNewUserFilterAttribute.SelectedItem.Text;
			filterSetCondition.filterOperator = _GetOperatorValueFromString(ddNewUserFilterOperator.SelectedValue);
			if (filterSetCondition.filterOperator == ExclusionFilterOperator.Is_present || filterSetCondition.filterOperator == ExclusionFilterOperator.Is_not_present)
			{
				filterSetCondition.Value = string.Empty;
			}
			else if (filterSetCondition.filterOperator == ExclusionFilterOperator.True || filterSetCondition.filterOperator == ExclusionFilterOperator.False)
			{
				filterSetCondition.Value = FilterSet.GetOperatorString(filterSetCondition.filterOperator);
				filterSetCondition.filterOperator = ExclusionFilterOperator.Equals;
			}
			else
			{
				filterSetCondition.Value = txtNewUserFilterValue.Text;
			}
			filterSetCondition.IsNumeric = m_fIsUserAttributeNumeric;
			m_userFilterSet.Add(filterSetCondition);
			_FillExistingFilterTables();
			m_fIsUserAttributeNumeric = false;
		}
	}

	private void ButtonNewGroupFilter_Click(object sender, EventArgs e)
	{
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			FilterSetCondition filterSetCondition = new FilterSetCondition();
			filterSetCondition.CDAttribute = ddNewGroupFilterAttribute.SelectedItem.Text;
			filterSetCondition.filterOperator = _GetOperatorValueFromString(ddNewGroupFilterOperator.SelectedValue);
			if (filterSetCondition.filterOperator == ExclusionFilterOperator.Is_present || filterSetCondition.filterOperator == ExclusionFilterOperator.Is_not_present)
			{
				filterSetCondition.Value = string.Empty;
			}
			else if (filterSetCondition.filterOperator == ExclusionFilterOperator.True || filterSetCondition.filterOperator == ExclusionFilterOperator.False)
			{
				filterSetCondition.Value = FilterSet.GetOperatorString(filterSetCondition.filterOperator);
				filterSetCondition.filterOperator = ExclusionFilterOperator.Equals;
			}
			else
			{
				filterSetCondition.Value = txtNewGroupFilterValue.Text;
			}
			filterSetCondition.IsNumeric = m_fIsGroupAttributeNumeric;
			m_groupFilterSet.Add(filterSetCondition);
			_FillExistingFilterTables();
			m_fIsGroupAttributeNumeric = false;
		}
	}

	private void RemoveUserFilter_Click(object sender, GridViewDeleteEventArgs e)
	{
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			m_userFilterSet.RemoveAt(e.RowIndex);
			SerializedUserFilterSets = FilterSet.SerializeConditionSets(m_userFilterSet);
			_FillExistingFilterTables();
		}
	}

	private void RemoveGroupFilter_Click(object sender, GridViewDeleteEventArgs e)
	{
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			m_groupFilterSet.RemoveAt(e.RowIndex);
			SerializedGroupFilterSets = FilterSet.SerializeConditionSets(m_groupFilterSet);
			_FillExistingFilterTables();
		}
	}

	private void UserAttributeSelection_Changed(object sender, EventArgs e)
	{
		DSMLAttribute selectedAttribute = GetSelectedAttribute(ddNewUserFilterAttribute, m_userAttributeList);
		_AddOperatorsToDropDown(ddNewUserFilterOperator, selectedAttribute);
		ProcessUserOperatorSelection();
		m_fIsUserAttributeNumeric = IsSelectedAttributeNumeric(ddNewUserFilterAttribute, m_userAttributeList);
	}

	private void ProcessUserOperatorSelection()
	{
		ExclusionFilterOperator exclusionFilterOperator = _GetOperatorValueFromString(ddNewUserFilterOperator.SelectedValue);
		if (exclusionFilterOperator == ExclusionFilterOperator.Is_present || exclusionFilterOperator == ExclusionFilterOperator.Is_not_present || exclusionFilterOperator == ExclusionFilterOperator.True || exclusionFilterOperator == ExclusionFilterOperator.False)
		{
			txtNewUserFilterValue.Enabled = false;
		}
		else
		{
			txtNewUserFilterValue.Enabled = true;
		}
	}

	private void GroupAttributeSelection_Changed(object sender, EventArgs e)
	{
		DSMLAttribute selectedAttribute = GetSelectedAttribute(ddNewGroupFilterAttribute, m_groupAttributeList);
		_AddOperatorsToDropDown(ddNewGroupFilterOperator, selectedAttribute);
		ProcessGroupOperatorSelection();
		m_fIsGroupAttributeNumeric = IsSelectedAttributeNumeric(ddNewGroupFilterAttribute, m_groupAttributeList);
	}

	private void ProcessGroupOperatorSelection()
	{
		ExclusionFilterOperator exclusionFilterOperator = _GetOperatorValueFromString(ddNewGroupFilterOperator.SelectedValue);
		if (exclusionFilterOperator == ExclusionFilterOperator.Is_present || exclusionFilterOperator == ExclusionFilterOperator.Is_not_present)
		{
			txtNewGroupFilterValue.Enabled = false;
		}
		else
		{
			txtNewGroupFilterValue.Enabled = true;
		}
	}

	private static DSMLAttribute GetSelectedAttribute(DropDownList ddAttribute, List<DSMLAttribute> attributeList)
	{
		string text = string.Empty;
		if (ddAttribute.Items.Count > 0)
		{
			text = ddAttribute.SelectedValue;
		}
		foreach (DSMLAttribute attribute in attributeList)
		{
			if (!string.IsNullOrEmpty(text) && text.Equals(attribute.Name, StringComparison.CurrentCulture))
			{
				return attribute;
			}
		}
		return null;
	}

	private static bool IsSelectedAttributeNumeric(DropDownList ddAttribute, List<DSMLAttribute> attributeList)
	{
		DSMLAttribute selectedAttribute = GetSelectedAttribute(ddAttribute, attributeList);
		if (selectedAttribute != null && selectedAttribute.Syntax == DSMLSyntax.Integer)
		{
			return true;
		}
		return false;
	}

	private void _FillConnectionExclusionFilterInfo(SPGridView filterGrid, List<FilterSetCondition> filterSetConditions)
	{
		if (m_connection == null || filterSetConditions == null)
		{
			return;
		}
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add("Attribute", typeof(string));
		dataTable.Columns.Add("Operator", typeof(string));
		dataTable.Columns.Add("Filter", typeof(string));
		foreach (FilterSetCondition filterSetCondition in filterSetConditions)
		{
			DataRow dataRow = dataTable.NewRow();
			dataRow["Attribute"] = filterSetCondition.CDAttribute;
			dataRow["Operator"] = _GetFilterOperatorString(filterSetCondition.filterOperator);
			dataRow["Filter"] = filterSetCondition.Value;
			dataTable.Rows.Add(dataRow);
		}
		DataView dataSource = new DataView(dataTable);
		filterGrid.DataSource = dataSource;
		filterGrid.DataBind();
		filterGrid.DataBoundHasBeenRaised = true;
	}

	private void _FillConnectionAttributesAndOperators(SPGridView filterGrid)
	{
		if (filterGrid == gridViewUsers)
		{
			if (m_userAttributeList == null || m_userAttributeList.Count == 0)
			{
				ddNewUserFilterAttribute.Enabled = false;
				ddNewUserFilterOperator.Enabled = false;
				txtNewUserFilterValue.Enabled = false;
				btnAddUserFilter.Enabled = false;
			}
			else
			{
				ddNewUserFilterAttribute.Enabled = true;
				ddNewUserFilterOperator.Enabled = true;
				txtNewUserFilterValue.Enabled = true;
				btnAddUserFilter.Enabled = true;
				_AddAtrributesToDropDown(ddNewUserFilterAttribute, m_userAttributeList);
				DSMLAttribute selectedAttribute = GetSelectedAttribute(ddNewUserFilterAttribute, m_userAttributeList);
				_AddOperatorsToDropDown(ddNewUserFilterOperator, selectedAttribute);
			}
		}
		else if (m_groupAttributeList == null || m_groupAttributeList.Count == 0)
		{
			ddNewGroupFilterAttribute.Enabled = false;
			ddNewGroupFilterOperator.Enabled = false;
			txtNewGroupFilterValue.Enabled = false;
			btnAddGroupFilter.Enabled = false;
		}
		else
		{
			ddNewGroupFilterAttribute.Enabled = true;
			ddNewGroupFilterOperator.Enabled = true;
			txtNewGroupFilterValue.Enabled = true;
			btnAddGroupFilter.Enabled = true;
			_AddAtrributesToDropDown(ddNewGroupFilterAttribute, m_groupAttributeList);
			DSMLAttribute selectedAttribute2 = GetSelectedAttribute(ddNewGroupFilterAttribute, m_groupAttributeList);
			_AddOperatorsToDropDown(ddNewGroupFilterOperator, selectedAttribute2);
		}
	}

	private void _AddAtrributesToDropDown(DropDownList ddAttribute, List<DSMLAttribute> attributeList)
	{
		attributeList.Sort(DSMLAttribute.CompareAttributeNames);
		ddAttribute.Items.Clear();
		if (m_connection == null)
		{
			return;
		}
		foreach (DSMLAttribute attribute in attributeList)
		{
			ListItem item = new ListItem(attribute.Name, attribute.Name);
			ddAttribute.Items.Add(item);
		}
	}

	private static bool _IsDSMLAttributeSupportedByOperator(ExclusionFilterOperator selectedOperator, DSMLSyntax dsmlSyntax)
	{
		bool flag = dsmlSyntax == DSMLSyntax.DN || dsmlSyntax == DSMLSyntax.String || dsmlSyntax == DSMLSyntax.CaseIgnoreString || dsmlSyntax == DSMLSyntax.NumericString || dsmlSyntax == DSMLSyntax.IA5String || dsmlSyntax == DSMLSyntax.Date;
		switch (selectedOperator)
		{
		case ExclusionFilterOperator.Equals:
		case ExclusionFilterOperator.Does_not_equal:
			if (flag || dsmlSyntax == DSMLSyntax.Integer || dsmlSyntax == DSMLSyntax.Integer)
			{
				return true;
			}
			break;
		case ExclusionFilterOperator.Starts_with:
		case ExclusionFilterOperator.Does_not_start_with:
		case ExclusionFilterOperator.Ends_with:
		case ExclusionFilterOperator.Does_not_end_with:
		case ExclusionFilterOperator.Contains:
		case ExclusionFilterOperator.Does_not_contain:
			if (flag)
			{
				return true;
			}
			break;
		case ExclusionFilterOperator.Is_present:
		case ExclusionFilterOperator.Is_not_present:
			if (flag || dsmlSyntax == DSMLSyntax.Boolean || dsmlSyntax == DSMLSyntax.Integer || dsmlSyntax == DSMLSyntax.LargeInteger || dsmlSyntax == DSMLSyntax.OctetString || dsmlSyntax == DSMLSyntax.UTCTime)
			{
				return true;
			}
			break;
		case ExclusionFilterOperator.True:
		case ExclusionFilterOperator.False:
			if (dsmlSyntax == DSMLSyntax.Boolean)
			{
				return true;
			}
			break;
		case ExclusionFilterOperator.Less_than:
		case ExclusionFilterOperator.Less_than_or_equal:
		case ExclusionFilterOperator.Greater_than:
		case ExclusionFilterOperator.Greater_than_or_equal:
		case ExclusionFilterOperator.Bit_on:
		case ExclusionFilterOperator.Bit_off:
			if (dsmlSyntax == DSMLSyntax.Integer)
			{
				return true;
			}
			break;
		}
		return false;
	}

	private void _AddOperatorsToDropDown(DropDownList ddOperator, DSMLAttribute selectedAttribute)
	{
		if (selectedAttribute == null)
		{
			return;
		}
		ddOperator.Items.Clear();
		foreach (ExclusionFilterOperator value in Enum.GetValues(typeof(ExclusionFilterOperator)))
		{
			if (_IsDSMLAttributeSupportedByOperator(value, selectedAttribute.Syntax))
			{
				ddOperator.Items.Add(new ListItem(_GetFilterOperatorString(value), Enum.GetName(typeof(ExclusionFilterOperator), value)));
			}
		}
	}

	private ExclusionFilterOperator _GetOperatorValueFromString(string operatorValue)
	{
		foreach (ExclusionFilterOperator value in Enum.GetValues(typeof(ExclusionFilterOperator)))
		{
			string name = Enum.GetName(typeof(ExclusionFilterOperator), value);
			if (name.Equals(operatorValue))
			{
				return value;
			}
		}
		return ExclusionFilterOperator.Equals;
	}

	private string _GetFilterOperatorString(ExclusionFilterOperator operatorType)
	{
		return operatorType switch
		{
			ExclusionFilterOperator.Equals => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_Equals), 
			ExclusionFilterOperator.Does_not_equal => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_NotEquals), 
			ExclusionFilterOperator.Starts_with => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_StartsWith), 
			ExclusionFilterOperator.Does_not_start_with => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_NotStartWith), 
			ExclusionFilterOperator.Ends_with => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_EndsWith), 
			ExclusionFilterOperator.Does_not_end_with => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_NotEndsWith), 
			ExclusionFilterOperator.Contains => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_Contains), 
			ExclusionFilterOperator.Does_not_contain => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_NotContains), 
			ExclusionFilterOperator.Is_present => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_IsPresent), 
			ExclusionFilterOperator.Is_not_present => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_NotIsPresent), 
			ExclusionFilterOperator.Less_than => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_LessThan), 
			ExclusionFilterOperator.Less_than_or_equal => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_LessThanOrEqual), 
			ExclusionFilterOperator.Greater_than => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_GreaterThan), 
			ExclusionFilterOperator.Greater_than_or_equal => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_GreaterThanOrEqual), 
			ExclusionFilterOperator.Bit_on => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_BitOn), 
			ExclusionFilterOperator.Bit_off => StringResourceManager.GetString(LocStringId.ProfileAdmin_EditPropertyMapping_Operator_BitOff), 
			ExclusionFilterOperator.True => StringResourceManager.GetString(LocStringId.AudienceRuleNewEdit_BooleanTrue_Text), 
			ExclusionFilterOperator.False => StringResourceManager.GetString(LocStringId.AudienceRuleNewEdit_BooleanFalse_Text), 
			_ => string.Empty, 
		};
	}
}

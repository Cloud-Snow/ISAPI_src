using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public class CredentialFieldSettingsSection : UserControl, IPostBackEventHandler
{
	protected SPGridView CredentialFieldsGridView;

	protected SPGridView CredentialFieldsGridViewEditMode;

	protected ToolBarButton addFieldButton;

	private string[] credentialTypes;

	private IList<TargetApplicationField> targetApplicationFields;

	private CredentialField[] defaultFields;

	private int FieldNumber
	{
		get
		{
			return (int)ViewState["FieldNumber"];
		}
		set
		{
			ViewState["FieldNumber"] = value;
		}
	}

	public AdminMode ControlMode
	{
		get
		{
			return (AdminMode)ViewState["ControlMode"];
		}
		set
		{
			ViewState["ControlMode"] = value;
		}
	}

	private string[] CurrentApplicationCredentialTypes
	{
		get
		{
			return (string[])ViewState["Types"];
		}
		set
		{
			ViewState["Types"] = value;
		}
	}

	private string[] CurrentApplicationCredentialFieldNames
	{
		get
		{
			return (string[])ViewState["Names"];
		}
		set
		{
			ViewState["Names"] = value;
		}
	}

	protected string FieldNameTitle
	{
		get
		{
			if (ControlMode == AdminMode.Create)
			{
				return Resources.ResourceManager.GetString("SSSAdmin_CredentialFieldNameTitle");
			}
			return Resources.ResourceManager.GetString("SSSAdmin_CredentialFieldNameTitleForEdit");
		}
	}

	protected string FieldTypeTitle
	{
		get
		{
			if (ControlMode == AdminMode.Create)
			{
				return Resources.ResourceManager.GetString("SSSAdmin_CredentialFieldTypeTitle");
			}
			return Resources.ResourceManager.GetString("SSSAdmin_CredentialFieldTypeTitleForEdit");
		}
	}

	protected static string FieldIsMaskedTitle => Resources.ResourceManager.GetString("SSSAdmin_CredentialFieldIsMaskedTitle");

	protected static string FieldDeteteTitle => Resources.ResourceManager.GetString("SSSAdmin_CredentialFieldDeleteTitle");

	public IList<TargetApplicationField> TargetApplicationFields
	{
		get
		{
			return targetApplicationFields;
		}
		set
		{
			targetApplicationFields = value;
		}
	}

	private CredentialField[] DefaultFields
	{
		get
		{
			if (defaultFields == null)
			{
				if (!LobiServerUtils.IsMultiTargetAppTypeDisabledInSSS())
				{
					defaultFields = new CredentialField[2]
					{
						new CredentialField(Resources.ResourceManager.GetString("SSSAdmin_FieldWindowsUserName"), masked: false, SecureStoreCredentialType.WindowsUserName),
						new CredentialField(Resources.ResourceManager.GetString("SSSAdmin_FieldWindowsPassword"), masked: true, SecureStoreCredentialType.WindowsPassword)
					};
				}
				else
				{
					defaultFields = new CredentialField[2]
					{
						new CredentialField(Resources.ResourceManager.GetString("SSSAdmin_FieldWindowsUserName"), masked: false, SecureStoreCredentialType.UserName),
						new CredentialField(Resources.ResourceManager.GetString("SSSAdmin_FieldWindowsPassword"), masked: true, SecureStoreCredentialType.Password)
					};
				}
			}
			return defaultFields;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!Page.IsPostBack)
		{
			if (ControlMode == AdminMode.Create)
			{
				InitializeGridViewForCreateMode();
			}
			else
			{
				addFieldButton.Visible = false;
				InitializeGridViewForEditMode();
			}
		}
		else
		{
			FillOutGridView(addNewRow: false);
		}
		if (ControlMode == AdminMode.Create)
		{
			CredentialFieldsGridViewEditMode.Visible = false;
		}
		else
		{
			CredentialFieldsGridView.Visible = false;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		RegisterScripts();
	}

	protected void AddField(object sender, EventArgs e)
	{
		FillOutGridView(addNewRow: true);
	}

	public DataTable GetFieldsInDataTable(out string errorMessage)
	{
		errorMessage = string.Empty;
		bool[] isMaskedSelections;
		string[] fieldNameValue = GetFieldNameValue(removeEmptyEntries: true, out isMaskedSelections);
		if (ControlMode == AdminMode.Create)
		{
			if (fieldNameValue.Length == 0)
			{
				DataTable dataTable = SSSAdminHelper.RenderBlankRows(1);
				FieldNumber = dataTable.Rows.Count;
				CredentialFieldsGridView.DataSource = dataTable;
				CredentialFieldsGridView.DataBind();
				errorMessage = Resources.ResourceManager.GetString("SSSAdmin_SpecifyOneOrMoreFields", CultureInfo.CurrentUICulture);
				return null;
			}
			if (fieldNameValue.Length < FieldNumber)
			{
				FillOutGridView(addNewRow: false);
				errorMessage = Resources.ResourceManager.GetString("SSSAdmin_NoBlankFieldAllowed", CultureInfo.CurrentUICulture);
				return null;
			}
		}
		else if (fieldNameValue.Length < FieldNumber)
		{
			FillOutGridView(addNewRow: false);
			errorMessage = Resources.ResourceManager.GetString("SSSAdmin_NoDeletingField", CultureInfo.CurrentUICulture);
			return null;
		}
		if (!ValidateCredentialTypes(GetCredentialTypes(), out errorMessage))
		{
			FillOutGridView(addNewRow: false);
			return null;
		}
		return ConstructFieldTableToPersist();
	}

	protected static bool IsMultiTargetAppTypeDisabledInSSS()
	{
		return LobiServerUtils.IsMultiTargetAppTypeDisabledInSSS();
	}

	private static bool ValidateCredentialTypes(string[] credentialTypeNames, out string errorMessage)
	{
		if (credentialTypeNames == null)
		{
			throw new ArgumentNullException("credentialTypes");
		}
		errorMessage = string.Empty;
		Type typeFromHandle = typeof(SecureStoreCredentialType);
		bool flag = false;
		bool flag2 = false;
		bool flag3 = false;
		bool flag4 = false;
		foreach (string value in credentialTypeNames)
		{
			switch ((SecureStoreCredentialType)Enum.Parse(typeFromHandle, value))
			{
			case SecureStoreCredentialType.WindowsUserName:
				flag = true;
				break;
			case SecureStoreCredentialType.WindowsPassword:
				flag2 = true;
				break;
			case SecureStoreCredentialType.CertificatePassword:
				flag3 = true;
				break;
			case SecureStoreCredentialType.Certificate:
				flag4 = true;
				break;
			}
		}
		if (flag3 && !flag4)
		{
			errorMessage = GetErrorMessage("SSSAdmin_FieldCertificatePassword", "SSSAdmin_FieldCertificate");
			return false;
		}
		if (flag && flag2)
		{
			return true;
		}
		if (!flag2 && !flag)
		{
			return true;
		}
		if (flag2)
		{
			errorMessage = GetErrorMessage("SSSAdmin_FieldWindowsPassword", "SSSAdmin_FieldWindowsUserName");
		}
		else
		{
			errorMessage = GetErrorMessage("SSSAdmin_FieldWindowsUserName", "SSSAdmin_FieldWindowsPassword");
		}
		return false;
	}

	private static string GetErrorMessage(string field1, string field2)
	{
		return string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_CredentialTypeValidationError", CultureInfo.CurrentUICulture), new object[2]
		{
			Resources.ResourceManager.GetString(field1, CultureInfo.CurrentUICulture),
			Resources.ResourceManager.GetString(field2, CultureInfo.CurrentUICulture)
		});
	}

	private string[] GetCredentialTypes()
	{
		if (credentialTypes == null)
		{
			if (ControlMode == AdminMode.Create)
			{
				string text = base.Request.Form["DdlCredentialType"];
				if (!string.IsNullOrEmpty(text))
				{
					credentialTypes = SSSAdminHelper.SplitStringUsingComma(text, StringSplitOptions.None);
				}
			}
			else
			{
				credentialTypes = CurrentApplicationCredentialTypes;
			}
		}
		return credentialTypes;
	}

	private void InitializeGridViewForCreateMode()
	{
		DataTable dataTable = SSSAdminHelper.ConstructFieldTable();
		for (int i = 0; i < DefaultFields.Length; i++)
		{
			DataRow dataRow = dataTable.NewRow();
			dataRow["Name"] = DefaultFields[i].fieldName;
			dataRow["IsMasked"] = DefaultFields[i].isMasked;
			dataRow["textBoxID"] = "FieldName" + i;
			dataRow["checkBoxID"] = "IsMasked" + i;
			dataRow["selectControlID"] = "SelectControl" + i;
			dataRow["ID"] = i;
			dataRow["Type"] = DefaultFields[i].credentialType.ToString();
			dataTable.Rows.Add(dataRow);
		}
		FieldNumber = DefaultFields.Length;
		CredentialFieldsGridView.DataSource = dataTable;
		CredentialFieldsGridView.DataBind();
	}

	private void InitializeGridViewForEditMode()
	{
		if (targetApplicationFields != null && targetApplicationFields.Count >= 1 && targetApplicationFields.Count <= 10)
		{
			DataTable dataTable = SSSAdminHelper.ConstructFieldTable();
			string[] array = new string[targetApplicationFields.Count];
			string[] array2 = new string[targetApplicationFields.Count];
			for (int i = 0; i < targetApplicationFields.Count; i++)
			{
				DataRow dataRow = dataTable.NewRow();
				dataRow["Name"] = targetApplicationFields[i].Name;
				array2[i] = targetApplicationFields[i].Name;
				dataRow["IsMasked"] = targetApplicationFields[i].IsMasked;
				dataRow["Type"] = targetApplicationFields[i].CredentialType.ToString();
				array[i] = targetApplicationFields[i].CredentialType.ToString();
				dataRow["textBoxID"] = "FieldName" + i;
				dataRow["checkBoxID"] = "IsMasked" + i;
				dataRow["selectControlID"] = "SelectControl" + i;
				dataTable.Rows.Add(dataRow);
			}
			CurrentApplicationCredentialTypes = array;
			CurrentApplicationCredentialFieldNames = array2;
			FieldNumber = targetApplicationFields.Count;
			CredentialFieldsGridViewEditMode.DataSource = dataTable;
			CredentialFieldsGridViewEditMode.DataBind();
		}
	}

	private void FillOutGridView(bool addNewRow)
	{
		bool[] isMaskedSelections;
		string[] fieldNameValue = GetFieldNameValue(removeEmptyEntries: false, out isMaskedSelections);
		DataTable dataTable = SSSAdminHelper.ConstructFieldTable();
		string[] array = GetCredentialTypes();
		for (int i = 0; i < fieldNameValue.Length; i++)
		{
			DataRow dataRow = dataTable.NewRow();
			dataRow["Name"] = fieldNameValue[i];
			dataRow["IsMasked"] = isMaskedSelections[i];
			dataRow["Type"] = array[i];
			dataRow["textBoxID"] = "FieldName" + i;
			dataRow["checkBoxID"] = "IsMasked" + i;
			dataRow["selectControlID"] = "SelectControl" + i;
			dataRow["ID"] = i;
			dataTable.Rows.Add(dataRow);
		}
		if (addNewRow)
		{
			DataRow dataRow2 = dataTable.NewRow();
			dataRow2["Name"] = string.Empty;
			dataRow2["IsMasked"] = false;
			dataRow2["Type"] = string.Empty;
			dataRow2["textBoxID"] = "FieldName" + fieldNameValue.Length;
			dataRow2["checkBoxID"] = "IsMasked" + fieldNameValue.Length;
			dataRow2["selectControlID"] = "SelectControl" + fieldNameValue.Length;
			dataRow2["ID"] = fieldNameValue.Length;
			dataTable.Rows.Add(dataRow2);
			FieldNumber++;
		}
		if (ControlMode == AdminMode.Create)
		{
			CredentialFieldsGridView.DataSource = dataTable;
			CredentialFieldsGridView.DataBind();
		}
		else
		{
			CredentialFieldsGridViewEditMode.DataSource = dataTable;
			CredentialFieldsGridViewEditMode.DataBind();
		}
	}

	private string[] GetFieldNameValue(bool removeEmptyEntries, out bool[] isMaskedSelections)
	{
		isMaskedSelections = new bool[FieldNumber];
		if (ControlMode == AdminMode.Create)
		{
			List<string> list = new List<string>();
			string empty = string.Empty;
			for (int i = 0; i < FieldNumber; i++)
			{
				empty = base.Request.Form["FieldName" + i];
				empty = (string.IsNullOrEmpty(empty) ? string.Empty : empty.Trim());
				if (empty.Length != 0 || !removeEmptyEntries)
				{
					list.Add(empty);
					isMaskedSelections[i] = GetIsMaskedSelection(i);
				}
			}
			return list.ToArray();
		}
		for (int j = 0; j < FieldNumber; j++)
		{
			isMaskedSelections[j] = GetIsMaskedSelection(j);
		}
		return CurrentApplicationCredentialFieldNames;
	}

	private bool GetIsMaskedSelection(int key)
	{
		if (!string.IsNullOrEmpty(base.Request.Form["IsMasked" + key]) && base.Request.Form["IsMasked" + key].Equals("on", StringComparison.OrdinalIgnoreCase))
		{
			return true;
		}
		return false;
	}

	private DataTable ConstructFieldTableToPersist()
	{
		bool[] isMaskedSelections;
		string[] fieldNameValue = GetFieldNameValue(removeEmptyEntries: false, out isMaskedSelections);
		string[] array = GetCredentialTypes();
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add("Name", typeof(string));
		dataTable.Columns.Add("IsMasked", typeof(bool));
		dataTable.Columns.Add("Type", typeof(string));
		for (int i = 0; i < fieldNameValue.Length; i++)
		{
			if (fieldNameValue[i].Trim().Length != 0)
			{
				DataRow dataRow = dataTable.NewRow();
				dataRow["Name"] = fieldNameValue[i].Trim();
				dataRow["IsMasked"] = isMaskedSelections[i];
				dataRow["Type"] = array[i];
				dataTable.Rows.Add(dataRow);
			}
		}
		return dataTable;
	}

	private void RegisterScripts()
	{
		string script = "\r\n                <script language=\"javascript\">\r\n                function ValidateFieldNumber()\r\n                {\r\n                    var reachMaxFieldNumber = \"" + Resources.ResourceManager.GetString("SSSAdmin_ReachMaxFieldNumber") + "\";\r\n                    if (" + FieldNumber + " >= " + 10 + " )\r\n                    {\r\n                        alert(reachMaxFieldNumber);\r\n                        return false;\r\n                    }\r\n                }\r\n\r\n                var postInProgress = false;\r\n                var serverBusyMessage=\"" + Resources.ResourceManager.GetString("SSSAdmin_ServerBusy") + "\";\r\n                function DeleteField(id)\r\n                {\r\n                    if (!postInProgress)\r\n                    {\r\n                        var atLeastOneField = \"" + Resources.ResourceManager.GetString("SSSAdmin_AtLeastOneField") + "\";\r\n                        if (" + FieldNumber + " <= 1)\r\n                        {\r\n                            alert(atLeastOneField);\r\n                            return;\r\n                        }\r\n                        \r\n                        postInProgress=true;\r\n                        __doPostBack('__Page',id);\r\n                    }\r\n                    else\r\n                    {\r\n                        window.status = serverBusyMessage;\r\n                    }\r\n                }\r\n                </script>\r\n                ";
		Page.ClientScript.RegisterClientScriptBlock(GetType(), "_credentialfields", script);
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		if (string.IsNullOrEmpty(eventArgument))
		{
			throw new ArgumentNullException("eventArgument");
		}
		try
		{
			int num = int.Parse(eventArgument, CultureInfo.InvariantCulture);
			bool[] isMaskedSelections;
			string[] fieldNameValue = GetFieldNameValue(removeEmptyEntries: false, out isMaskedSelections);
			using DataTable dataTable = SSSAdminHelper.ConstructFieldTable();
			bool flag = false;
			string[] array = GetCredentialTypes();
			for (int i = 0; i < fieldNameValue.Length; i++)
			{
				if (i != num)
				{
					DataRow dataRow = dataTable.NewRow();
					dataRow["Name"] = fieldNameValue[i];
					dataRow["IsMasked"] = isMaskedSelections[i];
					dataRow["Type"] = array[i];
					if (flag)
					{
						dataRow["textBoxID"] = "FieldName" + (i - 1);
						dataRow["checkBoxID"] = "IsMasked" + (i - 1);
						dataRow["selectControlID"] = "SelectControl" + (i - 1);
						dataRow["ID"] = i - 1;
					}
					else
					{
						dataRow["textBoxID"] = "FieldName" + i;
						dataRow["checkBoxID"] = "IsMasked" + i;
						dataRow["selectControlID"] = "SelectControl" + i;
						dataRow["ID"] = i;
					}
					dataTable.Rows.Add(dataRow);
				}
				else
				{
					flag = true;
				}
			}
			FieldNumber--;
			CredentialFieldsGridView.DataSource = dataTable;
			CredentialFieldsGridView.DataBind();
		}
		catch (FormatException)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Monitorable, "Field Id is in an invalid format.");
		}
	}

	public CredentialFieldSettingsSection()
	{
	}
}

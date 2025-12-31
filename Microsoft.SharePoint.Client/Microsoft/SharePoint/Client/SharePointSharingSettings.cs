using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.SharePointSharingSettings", ServerTypeId = "{07dbebdf-94bc-4a22-843a-323551f64fab}")]
public class SharePointSharingSettings : ClientObject
{
	[Remote]
	public string AddToGroupModeName
	{
		get
		{
			CheckUninitializedProperty("AddToGroupModeName");
			return (string)base.ObjectData.Properties["AddToGroupModeName"];
		}
	}

	[Remote]
	public IEnumerable<string> GroupNameLines
	{
		get
		{
			CheckUninitializedProperty("GroupNameLines");
			return (IEnumerable<string>)base.ObjectData.Properties["GroupNameLines"];
		}
	}

	[Remote]
	public IEnumerable<string> GroupRoleDefinitionNamesLines
	{
		get
		{
			CheckUninitializedProperty("GroupRoleDefinitionNamesLines");
			return (IEnumerable<string>)base.ObjectData.Properties["GroupRoleDefinitionNamesLines"];
		}
	}

	[Remote]
	public bool IsMobileView
	{
		get
		{
			CheckUninitializedProperty("IsMobileView");
			return (bool)base.ObjectData.Properties["IsMobileView"];
		}
	}

	[Remote]
	public bool PanelGivePermissionsVisible
	{
		get
		{
			CheckUninitializedProperty("PanelGivePermissionsVisible");
			return (bool)base.ObjectData.Properties["PanelGivePermissionsVisible"];
		}
	}

	[Remote]
	public bool PanelShowHideMoreOptionsVisible
	{
		get
		{
			CheckUninitializedProperty("PanelShowHideMoreOptionsVisible");
			return (bool)base.ObjectData.Properties["PanelShowHideMoreOptionsVisible"];
		}
	}

	[Remote]
	public bool PanelSimplifiedRoleSelectorVisible
	{
		get
		{
			CheckUninitializedProperty("PanelSimplifiedRoleSelectorVisible");
			return (bool)base.ObjectData.Properties["PanelSimplifiedRoleSelectorVisible"];
		}
	}

	[Remote]
	public PickerSettings PickerProperties
	{
		get
		{
			PickerSettings pickerSettings;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("PickerProperties", out var value))
			{
				pickerSettings = (PickerSettings)value;
			}
			else
			{
				pickerSettings = new PickerSettings(base.Context, new ObjectPathProperty(base.Context, base.Path, "PickerProperties"));
				base.ObjectData.ClientObjectProperties["PickerProperties"] = pickerSettings;
			}
			return pickerSettings;
		}
	}

	[Remote]
	public IEnumerable<string> RequiredScriptFileLinks
	{
		get
		{
			CheckUninitializedProperty("RequiredScriptFileLinks");
			return (IEnumerable<string>)base.ObjectData.Properties["RequiredScriptFileLinks"];
		}
	}

	[Remote]
	public IEnumerable<string> RoleDefinitionNameLines
	{
		get
		{
			CheckUninitializedProperty("RoleDefinitionNameLines");
			return (IEnumerable<string>)base.ObjectData.Properties["RoleDefinitionNameLines"];
		}
	}

	[Remote]
	public string SelectedGroup
	{
		get
		{
			CheckUninitializedProperty("SelectedGroup");
			return (string)base.ObjectData.Properties["SelectedGroup"];
		}
	}

	[Remote]
	public bool SharedWithEnabled
	{
		get
		{
			CheckUninitializedProperty("SharedWithEnabled");
			return (bool)base.ObjectData.Properties["SharedWithEnabled"];
		}
	}

	[Remote]
	public string SharingCssLink
	{
		get
		{
			CheckUninitializedProperty("SharingCssLink");
			return (string)base.ObjectData.Properties["SharingCssLink"];
		}
	}

	[Remote]
	public bool TabbedDialogEnabled
	{
		get
		{
			CheckUninitializedProperty("TabbedDialogEnabled");
			return (bool)base.ObjectData.Properties["TabbedDialogEnabled"];
		}
	}

	[Remote]
	public int TabToShow
	{
		get
		{
			CheckUninitializedProperty("TabToShow");
			return (int)base.ObjectData.Properties["TabToShow"];
		}
	}

	[Remote]
	public string txtEmailSubjectText
	{
		get
		{
			CheckUninitializedProperty("txtEmailSubjectText");
			return (string)base.ObjectData.Properties["txtEmailSubjectText"];
		}
	}

	[Remote]
	public string UserDisplayUrl
	{
		get
		{
			CheckUninitializedProperty("UserDisplayUrl");
			return (string)base.ObjectData.Properties["UserDisplayUrl"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SharePointSharingSettings(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "AddToGroupModeName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AddToGroupModeName"] = reader.ReadString();
			break;
		case "GroupNameLines":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GroupNameLines"] = reader.ReadList<string>();
			break;
		case "GroupRoleDefinitionNamesLines":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GroupRoleDefinitionNamesLines"] = reader.ReadList<string>();
			break;
		case "IsMobileView":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsMobileView"] = reader.ReadBoolean();
			break;
		case "PanelGivePermissionsVisible":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PanelGivePermissionsVisible"] = reader.ReadBoolean();
			break;
		case "PanelShowHideMoreOptionsVisible":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PanelShowHideMoreOptionsVisible"] = reader.ReadBoolean();
			break;
		case "PanelSimplifiedRoleSelectorVisible":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PanelSimplifiedRoleSelectorVisible"] = reader.ReadBoolean();
			break;
		case "PickerProperties":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("PickerProperties", PickerProperties, reader);
			PickerProperties.FromJson(reader);
			break;
		case "RequiredScriptFileLinks":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RequiredScriptFileLinks"] = reader.ReadList<string>();
			break;
		case "RoleDefinitionNameLines":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RoleDefinitionNameLines"] = reader.ReadList<string>();
			break;
		case "SelectedGroup":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SelectedGroup"] = reader.ReadString();
			break;
		case "SharedWithEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SharedWithEnabled"] = reader.ReadBoolean();
			break;
		case "SharingCssLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SharingCssLink"] = reader.ReadString();
			break;
		case "TabbedDialogEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TabbedDialogEnabled"] = reader.ReadBoolean();
			break;
		case "TabToShow":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TabToShow"] = reader.ReadInt32();
			break;
		case "txtEmailSubjectText":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["txtEmailSubjectText"] = reader.ReadString();
			break;
		case "UserDisplayUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UserDisplayUrl"] = reader.ReadString();
			break;
		}
		return flag;
	}
}

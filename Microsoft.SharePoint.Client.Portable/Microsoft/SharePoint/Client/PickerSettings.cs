using System.ComponentModel;
using Microsoft.SharePoint.Client.Utilities;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.PickerSettings", ServerTypeId = "{8d31357d-328a-45cc-a5ab-b15c9c83eb71}")]
public class PickerSettings : ClientObject
{
	[Remote]
	public bool AllowEmailAddresses
	{
		get
		{
			CheckUninitializedProperty("AllowEmailAddresses");
			return (bool)base.ObjectData.Properties["AllowEmailAddresses"];
		}
	}

	[Remote]
	public bool AllowOnlyEmailAddresses
	{
		get
		{
			CheckUninitializedProperty("AllowOnlyEmailAddresses");
			return (bool)base.ObjectData.Properties["AllowOnlyEmailAddresses"];
		}
	}

	[Remote]
	public string PrincipalAccountType
	{
		get
		{
			CheckUninitializedProperty("PrincipalAccountType");
			return (string)base.ObjectData.Properties["PrincipalAccountType"];
		}
	}

	[Remote]
	public PrincipalSource PrincipalSource
	{
		get
		{
			CheckUninitializedProperty("PrincipalSource");
			return (PrincipalSource)base.ObjectData.Properties["PrincipalSource"];
		}
	}

	[Remote]
	public int VisibleSuggestions
	{
		get
		{
			CheckUninitializedProperty("VisibleSuggestions");
			return (int)base.ObjectData.Properties["VisibleSuggestions"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public PickerSettings(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AllowEmailAddresses":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowEmailAddresses"] = reader.ReadBoolean();
			break;
		case "AllowOnlyEmailAddresses":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AllowOnlyEmailAddresses"] = reader.ReadBoolean();
			break;
		case "PrincipalAccountType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PrincipalAccountType"] = reader.ReadString();
			break;
		case "PrincipalSource":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PrincipalSource"] = reader.ReadEnum<PrincipalSource>();
			break;
		case "VisibleSuggestions":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["VisibleSuggestions"] = reader.ReadInt32();
			break;
		}
		return flag;
	}
}

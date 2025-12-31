using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.ChangedTermStore", ServerTypeId = "{db44a214-c48a-4607-8c77-4ac9ee96c263}")]
public sealed class ChangedTermStore : ChangedItem
{
	[Remote]
	public int ChangedLanguage
	{
		get
		{
			CheckUninitializedProperty("ChangedLanguage");
			return (int)base.ObjectData.Properties["ChangedLanguage"];
		}
	}

	[Remote]
	public bool IsDefaultLanguageChanged
	{
		get
		{
			CheckUninitializedProperty("IsDefaultLanguageChanged");
			return (bool)base.ObjectData.Properties["IsDefaultLanguageChanged"];
		}
	}

	[Remote]
	public bool IsFullFarmRestore
	{
		get
		{
			CheckUninitializedProperty("IsFullFarmRestore");
			return (bool)base.ObjectData.Properties["IsFullFarmRestore"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ChangedTermStore(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ChangedLanguage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ChangedLanguage"] = reader.ReadInt32();
			break;
		case "IsDefaultLanguageChanged":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsDefaultLanguageChanged"] = reader.ReadBoolean();
			break;
		case "IsFullFarmRestore":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsFullFarmRestore"] = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}

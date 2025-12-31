using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.TenantSettings", ServerTypeId = "{e9a11c41-0667-4c14-a4a5-e0d6cf67f6fa}")]
public sealed class TenantSettings : ClientObject
{
	[Remote]
	public string CorporateCatalogUrl
	{
		get
		{
			CheckUninitializedProperty("CorporateCatalogUrl");
			return (string)base.ObjectData.Properties["CorporateCatalogUrl"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TenantSettings(ClientRuntimeContext context, ObjectPath objectPath)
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
		string text;
		if ((text = peekedName) != null && text == "CorporateCatalogUrl")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CorporateCatalogUrl"] = reader.ReadString();
		}
		return flag;
	}

	[Remote]
	public static TenantSettings GetCurrent(ClientRuntimeContext Context)
	{
		object value = null;
		if (!Context.StaticObjects.TryGetValue("Microsoft$SharePoint$TenantSettings$Current", out value))
		{
			value = new TenantSettings(Context, new ObjectPathStaticProperty(Context, "{e9a11c41-0667-4c14-a4a5-e0d6cf67f6fa}", "Current"));
			Context.StaticObjects["Microsoft$SharePoint$TenantSettings$Current"] = value;
		}
		return (TenantSettings)value;
	}
}

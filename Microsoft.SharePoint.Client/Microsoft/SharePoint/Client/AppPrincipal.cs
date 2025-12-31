using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AppPrincipal", ServerTypeId = "{a19a4c61-d4c0-4100-9d47-a04be33af6f1}")]
public sealed class AppPrincipal : ClientObject
{
	[Remote]
	public string DisplayName
	{
		get
		{
			CheckUninitializedProperty("DisplayName");
			return (string)base.ObjectData.Properties["DisplayName"];
		}
	}

	[Remote]
	public IEnumerable<string> EndpointAuthorities
	{
		get
		{
			CheckUninitializedProperty("EndpointAuthorities");
			return (IEnumerable<string>)base.ObjectData.Properties["EndpointAuthorities"];
		}
	}

	[Remote]
	public string NameIdentifier
	{
		get
		{
			CheckUninitializedProperty("NameIdentifier");
			return (string)base.ObjectData.Properties["NameIdentifier"];
		}
	}

	[Remote]
	public IEnumerable<string> RedirectAddresses
	{
		get
		{
			CheckUninitializedProperty("RedirectAddresses");
			return (IEnumerable<string>)base.ObjectData.Properties["RedirectAddresses"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public AppPrincipal(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "DisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DisplayName"] = reader.ReadString();
			break;
		case "EndpointAuthorities":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EndpointAuthorities"] = reader.ReadList<string>();
			break;
		case "NameIdentifier":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NameIdentifier"] = reader.ReadString();
			break;
		case "RedirectAddresses":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RedirectAddresses"] = reader.ReadList<string>();
			break;
		}
		return flag;
	}
}

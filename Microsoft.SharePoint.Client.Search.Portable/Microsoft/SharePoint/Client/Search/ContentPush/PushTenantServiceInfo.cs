using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.ContentPush;

[ScriptType("Microsoft.SharePoint.Client.Search.ContentPush.PushTenantServiceInfo", ServerTypeId = "{e5bbc713-0fc0-4f7c-9322-ad09695faabd}")]
public sealed class PushTenantServiceInfo : ClientObject
{
	[Remote]
	public string AuthenticationRealm
	{
		get
		{
			CheckUninitializedProperty("AuthenticationRealm");
			return (string)base.ObjectData.Properties["AuthenticationRealm"];
		}
	}

	[Remote]
	public string EndpointAddress
	{
		get
		{
			CheckUninitializedProperty("EndpointAddress");
			return (string)base.ObjectData.Properties["EndpointAddress"];
		}
	}

	[Remote]
	public IDictionary<string, object> ServiceProperties
	{
		get
		{
			CheckUninitializedProperty("ServiceProperties");
			return (IDictionary<string, object>)base.ObjectData.Properties["ServiceProperties"];
		}
	}

	[Remote]
	public string TenantId
	{
		get
		{
			CheckUninitializedProperty("TenantId");
			return (string)base.ObjectData.Properties["TenantId"];
		}
	}

	[Remote]
	public IEnumerable<byte[]> ValidContentEncryptionCertificates
	{
		get
		{
			CheckUninitializedProperty("ValidContentEncryptionCertificates");
			return (IEnumerable<byte[]>)base.ObjectData.Properties["ValidContentEncryptionCertificates"];
		}
	}

	[Remote]
	public DateTime ValidUntil
	{
		get
		{
			CheckUninitializedProperty("ValidUntil");
			return (DateTime)base.ObjectData.Properties["ValidUntil"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public PushTenantServiceInfo(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AuthenticationRealm":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AuthenticationRealm"] = reader.ReadString();
			break;
		case "EndpointAddress":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EndpointAddress"] = reader.ReadString();
			break;
		case "ServiceProperties":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServiceProperties"] = reader.ReadDictionary<object>();
			break;
		case "TenantId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TenantId"] = reader.ReadString();
			break;
		case "ValidContentEncryptionCertificates":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ValidContentEncryptionCertificates"] = reader.ReadList<byte[]>();
			break;
		case "ValidUntil":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ValidUntil"] = reader.ReadDateTime();
			break;
		}
		return flag;
	}
}

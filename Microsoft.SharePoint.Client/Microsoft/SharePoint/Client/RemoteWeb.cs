using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.RemoteWeb", ServerTypeId = "{e31f488b-8615-4434-87a8-381b3af1ee3b}")]
public class RemoteWeb : ClientObject
{
	[Remote]
	public bool CanSendEmail
	{
		get
		{
			CheckUninitializedProperty("CanSendEmail");
			return (bool)base.ObjectData.Properties["CanSendEmail"];
		}
	}

	[Remote]
	public bool ShareByEmailEnabled
	{
		get
		{
			CheckUninitializedProperty("ShareByEmailEnabled");
			return (bool)base.ObjectData.Properties["ShareByEmailEnabled"];
		}
	}

	[Remote]
	public bool ShareByLinkEnabled
	{
		get
		{
			CheckUninitializedProperty("ShareByLinkEnabled");
			return (bool)base.ObjectData.Properties["ShareByLinkEnabled"];
		}
	}

	public RemoteWeb(ClientRuntimeContext context, string requestUrl)
		: this(context, new ObjectPathConstructor(context, "{e31f488b-8615-4434-87a8-381b3af1ee3b}", new object[1] { requestUrl }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public RemoteWeb(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CanSendEmail":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanSendEmail"] = reader.ReadBoolean();
			break;
		case "ShareByEmailEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ShareByEmailEnabled"] = reader.ReadBoolean();
			break;
		case "ShareByLinkEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ShareByLinkEnabled"] = reader.ReadBoolean();
			break;
		}
		return flag;
	}

	[Remote]
	public File GetFileByServerRelativeUrl(string serverRelativeFileUrl)
	{
		ClientRuntimeContext context = base.Context;
		return new File(context, new ObjectPathMethod(context, base.Path, "GetFileByServerRelativeUrl", new object[1] { serverRelativeFileUrl }));
	}

	[Remote]
	public List GetListById(Guid listGuid)
	{
		ClientRuntimeContext context = base.Context;
		return new List(context, new ObjectPathMethod(context, base.Path, "GetListById", new object[1] { listGuid }));
	}

	[Remote]
	public List GetListByServerRelativeUrl(string serverRelativeUrl)
	{
		ClientRuntimeContext context = base.Context;
		return new List(context, new ObjectPathMethod(context, base.Path, "GetListByServerRelativeUrl", new object[1] { serverRelativeUrl }));
	}

	[Remote]
	public Folder GetFolderByServerRelativeUrl(string serverRelativeUrl)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && serverRelativeUrl == null)
		{
			throw ClientUtility.CreateArgumentNullException("serverRelativeUrl");
		}
		Dictionary<string, Folder> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetFolderByServerRelativeUrl", out var value))
		{
			dictionary = (Dictionary<string, Folder>)value;
		}
		else
		{
			dictionary = new Dictionary<string, Folder>(StringComparer.OrdinalIgnoreCase);
			base.ObjectData.MethodReturnObjects["GetFolderByServerRelativeUrl"] = dictionary;
		}
		Folder value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(serverRelativeUrl, out value2))
		{
			return value2;
		}
		value2 = new Folder(context, new ObjectPathMethod(context, base.Path, "GetFolderByServerRelativeUrl", new object[1] { serverRelativeUrl }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[serverRelativeUrl] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}

	[Remote]
	public Group GetGroupById(int groupId)
	{
		ClientRuntimeContext context = base.Context;
		return new Group(context, new ObjectPathMethod(context, base.Path, "GetGroupById", new object[1] { groupId }));
	}
}

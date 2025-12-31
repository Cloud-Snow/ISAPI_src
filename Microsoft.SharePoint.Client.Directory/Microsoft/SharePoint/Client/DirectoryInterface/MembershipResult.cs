using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.MembershipResult", ServerTypeId = "{94323690-f7b8-45e0-a365-c0d11f291d62}")]
public class MembershipResult : ClientObject
{
	[Remote]
	public IList<Guid> GroupsList
	{
		get
		{
			CheckUninitializedProperty("GroupsList");
			return (IList<Guid>)base.ObjectData.Properties["GroupsList"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MembershipResult(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "GroupsList")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GroupsList"] = reader.ReadList<Guid>();
		}
		return flag;
	}
}

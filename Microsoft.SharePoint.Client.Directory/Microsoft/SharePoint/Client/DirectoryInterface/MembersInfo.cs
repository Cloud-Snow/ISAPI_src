using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.MembersInfo", ServerTypeId = "{c3891607-eaad-4b02-ad45-9beb53d28d38}")]
public class MembersInfo : ClientObject
{
	[Remote]
	public IEnumerable<string> MemberNames
	{
		get
		{
			CheckUninitializedProperty("MemberNames");
			return (IEnumerable<string>)base.ObjectData.Properties["MemberNames"];
		}
	}

	[Remote]
	public int TotalCount
	{
		get
		{
			CheckUninitializedProperty("TotalCount");
			return (int)base.ObjectData.Properties["TotalCount"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MembersInfo(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "MemberNames":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MemberNames"] = reader.ReadList<string>();
			break;
		case "TotalCount":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalCount"] = reader.ReadInt32();
			break;
		}
		return flag;
	}
}

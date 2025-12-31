using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.ChangedTerm", ServerTypeId = "{08a04a9a-c4ce-46d4-a2c3-5c369bc69780}")]
public sealed class ChangedTerm : ChangedItem
{
	[Remote]
	public IEnumerable<string> ChangedCustomProperties
	{
		get
		{
			CheckUninitializedProperty("ChangedCustomProperties");
			return (IEnumerable<string>)base.ObjectData.Properties["ChangedCustomProperties"];
		}
	}

	[Remote]
	public IEnumerable<string> ChangedLocalCustomProperties
	{
		get
		{
			CheckUninitializedProperty("ChangedLocalCustomProperties");
			return (IEnumerable<string>)base.ObjectData.Properties["ChangedLocalCustomProperties"];
		}
	}

	[Remote]
	public Guid GroupId
	{
		get
		{
			CheckUninitializedProperty("GroupId");
			return (Guid)base.ObjectData.Properties["GroupId"];
		}
	}

	[Remote]
	public IEnumerable<int> LcidsForChangedDescriptions
	{
		get
		{
			CheckUninitializedProperty("LcidsForChangedDescriptions");
			return (IEnumerable<int>)base.ObjectData.Properties["LcidsForChangedDescriptions"];
		}
	}

	[Remote]
	public IEnumerable<int> LcidsForChangedLabels
	{
		get
		{
			CheckUninitializedProperty("LcidsForChangedLabels");
			return (IEnumerable<int>)base.ObjectData.Properties["LcidsForChangedLabels"];
		}
	}

	[Remote]
	public Guid TermSetId
	{
		get
		{
			CheckUninitializedProperty("TermSetId");
			return (Guid)base.ObjectData.Properties["TermSetId"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ChangedTerm(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ChangedCustomProperties":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ChangedCustomProperties"] = reader.ReadList<string>();
			break;
		case "ChangedLocalCustomProperties":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ChangedLocalCustomProperties"] = reader.ReadList<string>();
			break;
		case "GroupId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GroupId"] = reader.ReadGuid();
			break;
		case "LcidsForChangedDescriptions":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LcidsForChangedDescriptions"] = reader.ReadList<int>();
			break;
		case "LcidsForChangedLabels":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LcidsForChangedLabels"] = reader.ReadList<int>();
			break;
		case "TermSetId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TermSetId"] = reader.ReadGuid();
			break;
		}
		return flag;
	}
}

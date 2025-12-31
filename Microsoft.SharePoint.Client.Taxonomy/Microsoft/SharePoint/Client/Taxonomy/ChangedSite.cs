using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.ChangedSite", ServerTypeId = "{fab02250-f233-461f-812e-ee265e246459}")]
public sealed class ChangedSite : ChangedItem
{
	[Remote]
	public Guid SiteId
	{
		get
		{
			CheckUninitializedProperty("SiteId");
			return (Guid)base.ObjectData.Properties["SiteId"];
		}
	}

	[Remote]
	public Guid TermId
	{
		get
		{
			CheckUninitializedProperty("TermId");
			return (Guid)base.ObjectData.Properties["TermId"];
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
	public ChangedSite(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "SiteId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SiteId"] = reader.ReadGuid();
			break;
		case "TermId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TermId"] = reader.ReadGuid();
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

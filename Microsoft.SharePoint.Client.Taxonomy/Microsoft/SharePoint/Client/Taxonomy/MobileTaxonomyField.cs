using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.MobileTaxonomyField", ServerTypeId = "{21743f26-63e3-432d-9093-89973bb23664}")]
public sealed class MobileTaxonomyField : ClientObject
{
	[Remote]
	public bool ReadOnly
	{
		get
		{
			CheckUninitializedProperty("ReadOnly");
			return (bool)base.ObjectData.Properties["ReadOnly"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MobileTaxonomyField(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "ReadOnly")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ReadOnly"] = reader.ReadBoolean();
		}
		return flag;
	}
}

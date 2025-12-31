using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.Audit", ServerTypeId = "{1307502c-2a94-4c1e-8ba6-30da4b0391f1}")]
public sealed class Audit : ClientObject
{
	[Remote]
	public AuditMaskType AuditFlags
	{
		get
		{
			CheckUninitializedProperty("AuditFlags");
			return (AuditMaskType)base.ObjectData.Properties["AuditFlags"];
		}
		set
		{
			base.ObjectData.Properties["AuditFlags"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AuditFlags", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Audit(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "AuditFlags")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AuditFlags"] = reader.ReadEnum<AuditMaskType>();
		}
		return flag;
	}

	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}
}

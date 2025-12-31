using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.BooleanCriterion", ServerTypeId = "{16d379b2-e752-405e-a05f-a8fe05aa0d07}")]
public sealed class BooleanCriterion : ClientObject
{
	[Remote]
	public BooleanCompareType CompareType
	{
		get
		{
			CheckUninitializedProperty("CompareType");
			return (BooleanCompareType)base.ObjectData.Properties["CompareType"];
		}
		set
		{
			base.ObjectData.Properties["CompareType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CompareType", value));
			}
		}
	}

	public BooleanCriterion(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{16d379b2-e752-405e-a05f-a8fe05aa0d07}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public BooleanCriterion(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "CompareType")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CompareType"] = reader.ReadEnum<BooleanCompareType>();
		}
		return flag;
	}
}

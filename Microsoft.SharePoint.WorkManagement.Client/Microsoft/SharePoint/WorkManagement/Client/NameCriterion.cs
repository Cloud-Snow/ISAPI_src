using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.NameCriterion", ServerTypeId = "{1c2a7a53-2cdd-4c21-8dd6-1673656eca45}")]
public sealed class NameCriterion : ClientObject
{
	[Remote]
	public StringCompareType CompareType
	{
		get
		{
			CheckUninitializedProperty("CompareType");
			return (StringCompareType)base.ObjectData.Properties["CompareType"];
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

	[Remote]
	public string CompareValue
	{
		get
		{
			CheckUninitializedProperty("CompareValue");
			return (string)base.ObjectData.Properties["CompareValue"];
		}
		set
		{
			base.ObjectData.Properties["CompareValue"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CompareValue", value));
			}
		}
	}

	public NameCriterion(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{1c2a7a53-2cdd-4c21-8dd6-1673656eca45}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public NameCriterion(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CompareType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CompareType"] = reader.ReadEnum<StringCompareType>();
			break;
		case "CompareValue":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CompareValue"] = reader.ReadString();
			break;
		}
		return flag;
	}
}

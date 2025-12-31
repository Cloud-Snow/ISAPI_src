using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.CustomAttributeFilter", ServerTypeId = "{0e21bb74-7473-48b1-9f7b-d1185ba1ca71}")]
public sealed class CustomAttributeFilter : ClientObject
{
	[Remote]
	public string[] Attributes
	{
		get
		{
			CheckUninitializedProperty("Attributes");
			return (string[])base.ObjectData.Properties["Attributes"];
		}
		set
		{
			base.ObjectData.Properties["Attributes"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Attributes", value));
			}
		}
	}

	[Remote]
	public CriterionConcatType ConcatType
	{
		get
		{
			CheckUninitializedProperty("ConcatType");
			return (CriterionConcatType)base.ObjectData.Properties["ConcatType"];
		}
		set
		{
			base.ObjectData.Properties["ConcatType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ConcatType", value));
			}
		}
	}

	public CustomAttributeFilter(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{0e21bb74-7473-48b1-9f7b-d1185ba1ca71}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public CustomAttributeFilter(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Attributes":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Attributes"] = reader.ReadStringArray();
			break;
		case "ConcatType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ConcatType"] = reader.ReadEnum<CriterionConcatType>();
			break;
		}
		return flag;
	}
}

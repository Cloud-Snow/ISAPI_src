using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.DateRangeCriterion", ServerTypeId = "{c9c79001-8e9d-4f24-860b-55bd22c13eae}")]
public sealed class DateRangeCriterion : ClientObject
{
	[Remote]
	public DateTime RangeEndValue
	{
		get
		{
			CheckUninitializedProperty("RangeEndValue");
			return (DateTime)base.ObjectData.Properties["RangeEndValue"];
		}
		set
		{
			base.ObjectData.Properties["RangeEndValue"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RangeEndValue", value));
			}
		}
	}

	[Remote]
	public DateTime RangeStartValue
	{
		get
		{
			CheckUninitializedProperty("RangeStartValue");
			return (DateTime)base.ObjectData.Properties["RangeStartValue"];
		}
		set
		{
			base.ObjectData.Properties["RangeStartValue"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RangeStartValue", value));
			}
		}
	}

	public DateRangeCriterion(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{c9c79001-8e9d-4f24-860b-55bd22c13eae}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public DateRangeCriterion(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "RangeEndValue":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RangeEndValue"] = reader.ReadDateTime();
			break;
		case "RangeStartValue":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RangeStartValue"] = reader.ReadDateTime();
			break;
		}
		return flag;
	}
}

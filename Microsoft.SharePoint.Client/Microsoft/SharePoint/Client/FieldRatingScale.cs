using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldRatingScale", ServerTypeId = "{66d84fdd-bdb2-4e21-bed0-67f3eab33de4}")]
public class FieldRatingScale : FieldMultiChoice
{
	[Remote]
	public int GridEndNumber
	{
		get
		{
			CheckUninitializedProperty("GridEndNumber");
			return (int)base.ObjectData.Properties["GridEndNumber"];
		}
		set
		{
			base.ObjectData.Properties["GridEndNumber"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "GridEndNumber", value));
			}
		}
	}

	[Remote]
	public string GridNAOptionText
	{
		get
		{
			CheckUninitializedProperty("GridNAOptionText");
			return (string)base.ObjectData.Properties["GridNAOptionText"];
		}
		set
		{
			base.ObjectData.Properties["GridNAOptionText"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "GridNAOptionText", value));
			}
		}
	}

	[Remote]
	public int GridStartNumber
	{
		get
		{
			CheckUninitializedProperty("GridStartNumber");
			return (int)base.ObjectData.Properties["GridStartNumber"];
		}
		set
		{
			base.ObjectData.Properties["GridStartNumber"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "GridStartNumber", value));
			}
		}
	}

	[Remote]
	public string GridTextRangeAverage
	{
		get
		{
			CheckUninitializedProperty("GridTextRangeAverage");
			return (string)base.ObjectData.Properties["GridTextRangeAverage"];
		}
		set
		{
			base.ObjectData.Properties["GridTextRangeAverage"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "GridTextRangeAverage", value));
			}
		}
	}

	[Remote]
	public string GridTextRangeHigh
	{
		get
		{
			CheckUninitializedProperty("GridTextRangeHigh");
			return (string)base.ObjectData.Properties["GridTextRangeHigh"];
		}
		set
		{
			base.ObjectData.Properties["GridTextRangeHigh"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "GridTextRangeHigh", value));
			}
		}
	}

	[Remote]
	public string GridTextRangeLow
	{
		get
		{
			CheckUninitializedProperty("GridTextRangeLow");
			return (string)base.ObjectData.Properties["GridTextRangeLow"];
		}
		set
		{
			base.ObjectData.Properties["GridTextRangeLow"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "GridTextRangeLow", value));
			}
		}
	}

	[Remote]
	public int RangeCount
	{
		get
		{
			CheckUninitializedProperty("RangeCount");
			return (int)base.ObjectData.Properties["RangeCount"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldRatingScale(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "GridEndNumber":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GridEndNumber"] = reader.ReadInt32();
			break;
		case "GridNAOptionText":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GridNAOptionText"] = reader.ReadString();
			break;
		case "GridStartNumber":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GridStartNumber"] = reader.ReadInt32();
			break;
		case "GridTextRangeAverage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GridTextRangeAverage"] = reader.ReadString();
			break;
		case "GridTextRangeHigh":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GridTextRangeHigh"] = reader.ReadString();
			break;
		case "GridTextRangeLow":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GridTextRangeLow"] = reader.ReadString();
			break;
		case "RangeCount":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RangeCount"] = reader.ReadInt32();
			break;
		}
		return flag;
	}
}

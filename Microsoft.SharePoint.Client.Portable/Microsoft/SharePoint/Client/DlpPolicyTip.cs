using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.DlpPolicyTip", ServerTypeId = "{4fc085d6-53cb-4668-bc9b-ae1e54209812}")]
public class DlpPolicyTip : ClientObject
{
	[Remote]
	public string AppliedActionsText
	{
		get
		{
			CheckUninitializedProperty("AppliedActionsText");
			return (string)base.ObjectData.Properties["AppliedActionsText"];
		}
	}

	[Remote]
	public string ComplianceUrl
	{
		get
		{
			CheckUninitializedProperty("ComplianceUrl");
			return (string)base.ObjectData.Properties["ComplianceUrl"];
		}
	}

	[Remote]
	public string GeneralText
	{
		get
		{
			CheckUninitializedProperty("GeneralText");
			return (string)base.ObjectData.Properties["GeneralText"];
		}
	}

	[Remote]
	public DateTime LastProcessedTime
	{
		get
		{
			CheckUninitializedProperty("LastProcessedTime");
			return (DateTime)base.ObjectData.Properties["LastProcessedTime"];
		}
	}

	[Remote]
	public IEnumerable<string> MatchedConditionDescriptions
	{
		get
		{
			CheckUninitializedProperty("MatchedConditionDescriptions");
			return (IEnumerable<string>)base.ObjectData.Properties["MatchedConditionDescriptions"];
		}
	}

	[Remote]
	public RuleOverrideOptions OverrideOptions
	{
		get
		{
			CheckUninitializedProperty("OverrideOptions");
			return (RuleOverrideOptions)base.ObjectData.Properties["OverrideOptions"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public DlpPolicyTip(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AppliedActionsText":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AppliedActionsText"] = reader.ReadString();
			break;
		case "ComplianceUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ComplianceUrl"] = reader.ReadString();
			break;
		case "GeneralText":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GeneralText"] = reader.ReadString();
			break;
		case "LastProcessedTime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastProcessedTime"] = reader.ReadDateTime();
			break;
		case "MatchedConditionDescriptions":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MatchedConditionDescriptions"] = reader.ReadList<string>();
			break;
		case "OverrideOptions":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OverrideOptions"] = reader.ReadEnum<RuleOverrideOptions>();
			break;
		}
		return flag;
	}
}

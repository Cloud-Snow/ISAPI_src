using System.Collections.Generic;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPPolicyParserFactory : IPolicyParserFactory
{
	public IEnumerable<string> GetSupportedActions()
	{
		List<string> list = new List<string>();
		list.Add("Hold");
		list.Add("RetentionExpire");
		list.Add("RetentionRecycle");
		list.Add("BlockAccess");
		list.Add("GenerateIncidentReport");
		list.Add("NotifyUser");
		list.Add("Encrypt");
		return list;
	}

	public PredicateCondition CreatePredicate(string predicateName, Property property, List<List<KeyValuePair<string, string>>> valueEntries)
	{
		return null;
	}

	public PredicateCondition CreatePredicate(string predicateName, Property property, List<string> valueEntries)
	{
		return predicateName switch
		{
			"is" => new SPIsPredicate(property, valueEntries), 
			"isMemberOf" => new SPIsMemberOfPredicate(property, valueEntries), 
			_ => null, 
		};
	}

	public Action CreateAction(string actionName, List<Argument> arguments, string externalName)
	{
		switch (actionName)
		{
		case "RetentionExpire":
		{
			SPDeleteAction sPDeleteAction = new SPDeleteAction();
			sPDeleteAction.ExternalName = externalName;
			return sPDeleteAction;
		}
		case "RetentionRecycle":
		{
			SPRecycleAction sPRecycleAction = new SPRecycleAction();
			sPRecycleAction.ExternalName = externalName;
			return sPRecycleAction;
		}
		case "Hold":
			return new SPHoldAction(arguments, externalName);
		case "BlockAccess":
			return new SPBlockAccessAction(arguments, externalName);
		case "GenerateIncidentReport":
			return new SPGenerateIncidentReportAction(arguments, externalName);
		case "NotifyUser":
			return new SPNotifyUserAction(arguments, externalName);
		default:
			return null;
		}
	}

	public Property CreateProperty(string propertyName, string typeName)
	{
		return null;
	}
}

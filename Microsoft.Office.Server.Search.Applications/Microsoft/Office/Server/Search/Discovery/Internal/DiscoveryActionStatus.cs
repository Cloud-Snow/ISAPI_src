using System;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Discovery.Internal;

[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2010/11")]
public class DiscoveryActionStatus : IDiscoveryActionStatus, IDiscoveryActionCoreProperties
{
	private Guid actionId;

	private Guid discoveryConsoleId;

	private DiscoveryActionType actionType;

	private Guid caseId;

	private Guid holdId;

	private DiscoveryStatus status;

	private string errorMessage;

	private DateTime timeCreated;

	[DataMember]
	public Guid ActionId
	{
		get
		{
			return actionId;
		}
		set
		{
			actionId = value;
		}
	}

	[DataMember]
	public Guid DiscoveryConsoleId
	{
		get
		{
			return discoveryConsoleId;
		}
		set
		{
			discoveryConsoleId = value;
		}
	}

	[DataMember]
	public DiscoveryActionType ActionType
	{
		get
		{
			return actionType;
		}
		set
		{
			actionType = value;
		}
	}

	[DataMember]
	public Guid CaseId
	{
		get
		{
			return caseId;
		}
		set
		{
			caseId = value;
		}
	}

	[DataMember]
	public Guid HoldId
	{
		get
		{
			return holdId;
		}
		set
		{
			holdId = value;
		}
	}

	[DataMember]
	public DiscoveryStatus Status
	{
		get
		{
			return status;
		}
		set
		{
			status = value;
		}
	}

	[DataMember]
	public string ErrorMessage
	{
		get
		{
			return errorMessage;
		}
		set
		{
			errorMessage = value;
		}
	}

	[DataMember]
	public DateTime TimeCreated
	{
		get
		{
			return timeCreated;
		}
		set
		{
			timeCreated = value;
		}
	}

	public DiscoveryActionStatus()
	{
		SetDefaults();
	}

	public static DiscoveryActionStatus FromDiscoveryAction(IDiscoveryAction action, DiscoveryStatus status, string errorMsg)
	{
		if (action == null)
		{
			throw new ArgumentNullException("action");
		}
		DiscoveryActionStatus discoveryActionStatus = new DiscoveryActionStatus();
		discoveryActionStatus.ActionId = action.ActionId;
		discoveryActionStatus.DiscoveryConsoleId = action.DiscoveryConsoleId;
		discoveryActionStatus.ActionType = action.ActionType;
		discoveryActionStatus.CaseId = action.CaseId;
		discoveryActionStatus.HoldId = action.HoldId;
		discoveryActionStatus.TimeCreated = action.TimeCreated;
		discoveryActionStatus.Status = status;
		discoveryActionStatus.ErrorMessage = errorMsg;
		return discoveryActionStatus;
	}

	internal static DiscoveryActionStatus[] FromDiscoveryActions(IList<IDiscoveryAction> actions, DiscoveryStatus status, string errorMsg)
	{
		DiscoveryActionStatus[] array = new DiscoveryActionStatus[actions.Count];
		for (int i = 0; i < actions.Count; i++)
		{
			array[i] = FromDiscoveryAction(actions[i], status, errorMsg);
		}
		return array;
	}

	private void SetDefaults()
	{
		actionId = Guid.Empty;
		discoveryConsoleId = Guid.Empty;
		actionType = DiscoveryActionType.Invalid;
		caseId = Guid.Empty;
		holdId = Guid.Empty;
		status = DiscoveryStatus.Failed;
		errorMessage = string.Empty;
		timeCreated = DateTime.MinValue;
	}
}

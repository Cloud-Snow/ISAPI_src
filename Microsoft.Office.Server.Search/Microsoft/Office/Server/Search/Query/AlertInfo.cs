using System;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents information about a search alert.</summary>
[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[Obsolete("This class is replaced by the query property bag, using the keys SearchAlert.PropBagKey_ChangeType and SearchAlert.PropBagKey_AlertBaselineTime.")]
public sealed class AlertInfo : ICloneable
{
	internal DateTime lastUpdateTime;

	internal AlertChangeType changeType;

	/// <summary>Specifies the date and time when the search alert was last generated.</summary>
	[DataMember]
	public DateTime LastUpdateTime
	{
		get
		{
			return lastUpdateTime;
		}
		set
		{
			lastUpdateTime = value;
		}
	}

	/// <summary>Specifies the type of changes that will generate the search alert.</summary>
	[DataMember]
	public AlertChangeType ChangeType
	{
		get
		{
			return changeType;
		}
		set
		{
			changeType = value;
		}
	}

	/// <summary>Determines whether the current <see cref="T:Microsoft.Office.Server.Search.Query.AlertInfo" /> object is equal to another object (possibly of unknown type).
	/// </summary>
	/// <returns>true if the current object is equal to the object that was passed as an argument; otherwise, false.</returns>
	/// <param name="other">An object to compare with the current object.</param>
	public override bool Equals(object other)
	{
		if (!(other is AlertInfo alertInfo))
		{
			return false;
		}
		if (lastUpdateTime == alertInfo.lastUpdateTime && changeType == alertInfo.changeType)
		{
			return true;
		}
		return false;
	}

	/// <summary>Returns a hash code for this instance of the <see cref="T:Microsoft.Office.Server.Search.Query.AlertInfo" /> class. </summary>
	/// <returns>The hash code for the current object.</returns>
	public override int GetHashCode()
	{
		return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.CombineHashCodes(lastUpdateTime.GetHashCode(), (int)changeType);
	}

	public object Clone()
	{
		AlertInfo alertInfo = new AlertInfo();
		alertInfo.LastUpdateTime = LastUpdateTime;
		alertInfo.ChangeType = ChangeType;
		return alertInfo;
	}

	public override string ToString()
	{
		return $"{LastUpdateTime.ToString()},{ChangeType.ToString()}";
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.AlertInfo" /> class.</summary>
	public AlertInfo()
	{
	}
}

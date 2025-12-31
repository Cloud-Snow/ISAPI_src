using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Search;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class EntityInstanceEnumeratorHandle
{
	private static Random randomGenerator = new Random();

	private long temporalValue;

	private int randomValue;

	internal EntityInstanceEnumeratorHandle()
	{
		temporalValue = DateTime.Now.Ticks;
		randomValue = randomGenerator.Next();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="obj">..</param>
	public override bool Equals(object obj)
	{
		if (obj is EntityInstanceEnumeratorHandle entityInstanceEnumeratorHandle && entityInstanceEnumeratorHandle.temporalValue == temporalValue && entityInstanceEnumeratorHandle.randomValue == randomValue)
		{
			return true;
		}
		return false;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override int GetHashCode()
	{
		return checked(temporalValue + randomValue).GetHashCode();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override string ToString()
	{
		return temporalValue.ToString(CultureInfo.CurrentCulture) + ":" + randomValue.ToString(CultureInfo.CurrentCulture);
	}
}

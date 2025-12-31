using System;
using Microsoft.Office.RecordsManagement.Internal;

namespace Microsoft.Office.RecordsManagement.Holds;

/// <summary>Represents the exception that is thrown when an attempt is made to create an invalid <see cref="T:Microsoft.Office.RecordsManagement.Holds.Hold" /> object.</summary>
[Serializable]
public sealed class AlreadyOnHoldException : Exception
{
	/// <summary>Constructs an instance of an <see cref="T:Microsoft.Office.RecordsManagement.Holds.AlreadyOnHoldException" /> object.</summary>
	public AlreadyOnHoldException()
		: base(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionItemOnHold))
	{
	}
}

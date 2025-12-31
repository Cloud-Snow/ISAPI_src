using System;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents the struct of the conflict data.</summary>
[Serializable]
public struct ConflictData
{
	/// <summary>Specifies name of the field.</summary>
	public string fieldName;

	/// <summary>Specifies full name of the field.</summary>
	public string fieldFullName;

	/// <summary>Specifies the current value of the conflicting data in the cache.</summary>
	public string currentValue;

	/// <summary>Specifies the authoritative value of the conflicting data in the cache.</summary>
	public string authoritativeValue;
}

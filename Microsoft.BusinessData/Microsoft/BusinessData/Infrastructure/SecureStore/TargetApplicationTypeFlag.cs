using System;

namespace Microsoft.BusinessData.Infrastructure.SecureStore;

/// <summary>Represents the enumeration of the bitmask flags for the <see cref="T:Microsoft.BusinessData.Infrastructure.SecureStore.TargetApplicationType" /> class.</summary>
[Flags]
public enum TargetApplicationTypeFlag
{
	/// <summary>Specifies the bitmask for individual application (= 0).</summary>
	IndividualFlag = 0,
	/// <summary>Specifies the bitmask for group application (=1).</summary>
	GroupFlag = 1,
	/// <summary>Specifies the bitmask for enabling tickets for the application (=2).</summary>
	EnableTicketFlag = 2,
	/// <summary>Specifies the bitmask for marking an application as a restricted application (=4).</summary>
	RestrictedFlag = 4
}

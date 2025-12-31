namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies how and when fixed costs are to be charged to the cost of a task.</summary>
public enum FixedCostAccrual
{
	/// <summary>Value=0. The fixed cost accrual mode is not specified. This constant is used in place of a DBNull value.</summary>
	NotSpecified,
	/// <summary>Value=1. Costs are accrued as soon as the task starts. A task begins when a date is entered in the ActualStart field.</summary>
	Start,
	/// <summary>Value=3. Costs are not accrued until the remaining work is zero.</summary>
	End,
	/// <summary>Value=2. This is the default value. Costs accrue as work is scheduled to occur and as actual work is reported.</summary>
	Prorated
}

using Microsoft.BusinessData.SystemSpecific;

namespace Microsoft.BusinessData.Infrastructure.Throttle;

/// <summary>Represents the interface implemented by the LoadController class that contains the throttling rules for scopes. </summary>
public interface ILoadController
{
	/// <summary>Determines whether a throttling rule exists for the given ThrottleType object and ThrottleScope object.</summary>
	/// <returns>true if a throttling rule exists for the given ThrottleType and ThrottleScope; otherwise, false.</returns>
	/// <param name="throttleScope">The throttle scope for which the throttling rule default value must be returned.</param>
	/// <param name="throttleType">The throttle type for which the throttling rule default value must be returned.</param>
	bool ContainsThrottleRule(ThrottleScope throttleScope, ThrottleType throttleType);

	/// <summary>Determines whether the throttle rule is enabled for a given ThrottleScope object and ThrottleType object .</summary>
	/// <returns>true if the rule is enabled; otherwise, false</returns>
	/// <param name="throttleScope">The given throttle scope.</param>
	/// <param name="throttleType">The given throttle type.</param>
	bool IsThrottleRuleEnabled(ThrottleScope throttleScope, ThrottleType throttleType);

	/// <summary>Returns the default value for the given ThrottleScope object and ThrottleType object.</summary>
	/// <returns>The default value.</returns>
	/// <param name="throttleScope">The given throttle scope.</param>
	/// <param name="throttleType">The given throttle type.</param>
	int GetThrottleRuleDefault(ThrottleScope throttleScope, ThrottleType throttleType);

	/// <summary>Returns the maximum value for the given ThrottleScope object and ThrottleType object.</summary>
	/// <returns>The maximum value.</returns>
	/// <param name="throttleScope">The given throttle scope.</param>
	/// <param name="throttleType">The given throttle type.</param>
	int GetThrottleRuleMax(ThrottleScope throttleScope, ThrottleType throttleType);

	/// <summary>Overrides the default value set by the administrator.</summary>
	/// <param name="throttleScope">The given throttle scope.</param>
	/// <param name="throttleType">The given throttle type.</param>
	/// <param name="defaultValue">The default value.</param>
	void OverrideThrottleRuleDefault(ThrottleScope throttleScope, ThrottleType throttleType, int defaultValue);
}

using System;
using System.Globalization;
using Microsoft.Ceres.ContentEngine.Util.Tags;

namespace Microsoft.Office.Server.Search.Analytics;

internal class FollowSignalValidator : ISignalValidator
{
	public void ValidateSignal(AnalyticsSignal signal)
	{
		if (signal.Action.ActionType == TagUtils.FollowSignalAction)
		{
			FollowSignalProperties followSignal;
			SignalValidationStatus signalValidationStatus = TagUtils.TryParseFollowSignal(signal.Action.ActionType, signal.Action.Properties, out followSignal);
			if (signalValidationStatus.Status == SignalStatus.MissingParameter)
			{
				throw new AnalyticsSignalArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.SignalStoreParameterMustBeSet), new object[1] { signalValidationStatus.ParameterName }));
			}
			if (signalValidationStatus.Status == SignalStatus.InvalidPrameterValue)
			{
				throw new AnalyticsSignalArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.SignalStoreInvalidParameterValue), new object[2] { signalValidationStatus.ParameterName, signalValidationStatus.ValidValues }));
			}
			return;
		}
		throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "FollowSignalValidator: Validator is invoked for incorrect signal type: {0}, expected: {1}", new object[2]
		{
			signal.Action.ActionType,
			TagUtils.FollowSignalAction
		}), "signal");
	}
}

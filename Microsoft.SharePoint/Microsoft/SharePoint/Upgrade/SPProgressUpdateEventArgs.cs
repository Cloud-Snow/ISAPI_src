using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides event arguments for the progress update event.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPProgressUpdateEventArgs : EventArgs
{
	private string m_feature;

	private uint m_numSteps;

	private uint m_currStep;

	private double m_percentage;

	internal string Feature => m_feature;

	internal uint TotalSteps => m_numSteps;

	internal uint CurrentStep => m_currStep;

	internal double Percentage => m_percentage;

	public SPProgressUpdateEventArgs(string feature, double percentage)
	{
		if (feature == null)
		{
			throw new ArgumentNullException(string.Format(CultureInfo.InvariantCulture, "feature"));
		}
		m_feature = feature;
		m_percentage = percentage;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.SPProgressUpdateEventArgs" /> class.</summary>
	/// <param name="feature">A string describing the feature that is being upgraded.</param>
	/// <param name="numSteps">A 32-bit unsigned integer that specifies the number of steps involved in the current upgrade sequence.</param>
	/// <param name="currentStep">A 32-bit unsigned integer that specifies the number of the step that is currently being executed by the upgrade sequence.</param>
	public SPProgressUpdateEventArgs(string feature, uint numSteps, uint currentStep)
	{
		if (feature == null)
		{
			throw new ArgumentNullException(string.Format(CultureInfo.InvariantCulture, "feature"));
		}
		if (currentStep > numSteps)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "The current step cannot be greater than the total number of steps"), string.Format(CultureInfo.InvariantCulture, "currentStep"));
		}
		m_feature = feature;
		m_numSteps = numSteps;
		m_currStep = currentStep;
	}
}

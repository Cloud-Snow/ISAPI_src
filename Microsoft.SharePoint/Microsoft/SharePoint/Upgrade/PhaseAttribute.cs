using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides a definition for an attribute that can be used to divide the upgrade of an object into distinct phases. Each phase can have one or more upgrade sequences.</summary>
[AttributeUsage(AttributeTargets.Class)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PhaseAttribute : Attribute
{
	private int m_nPhase;

	/// <summary>Gets the phase number of the upgrade.</summary>
	/// <returns>A 32-bit integer that indicates the phase number.</returns>
	public int Phase => m_nPhase;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.PhaseAttribute" /> class.</summary>
	/// <param name="phase">A 32-bit integer that specifies the phase number.</param>
	public PhaseAttribute(int phase)
	{
		m_nPhase = phase;
	}
}

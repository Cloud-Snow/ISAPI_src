using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Holds information about an asynchronous Directory Management Service request.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDistributionGroupJobData
{
	private int m_JobId;

	private SPDistributionGroupJobType m_JobType;

	/// <summary>Gets the identifier (ID) of the asynchronous Directory Management Service request.</summary>
	/// <returns>As 32-bit integer that indicates the ID of the asynchronous request.</returns>
	public int JobId => m_JobId;

	/// <summary>Gets the type of the asynchronous Directory Management Service request.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPDistributionGroupJobType" /> value that indicates the type of the asynchronous request.</returns>
	public SPDistributionGroupJobType JobType => m_JobType;

	internal SPDistributionGroupJobData(int jobId, SPDistributionGroupJobType jobType)
	{
		m_JobId = jobId;
		m_JobType = jobType;
	}
}

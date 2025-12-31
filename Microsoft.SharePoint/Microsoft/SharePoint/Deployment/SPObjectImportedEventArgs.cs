using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Deployment;

/// <summary>Encapsulates event data for the import operation.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPObjectImportedEventArgs : EventArgs
{
	internal delegate void TargetURLAndIdCallback(DeploymentObject deployObject, out string targetUrl, out Guid targetId);

	private string m_sourceUrl;

	private string m_targetUrl;

	private Guid m_sourceId;

	private Guid m_targetId;

	private SPDeploymentObjectType m_type;

	private TargetURLAndIdCallback m_targetUrlIdCallback;

	private DeploymentObject m_deployObject;

	/// <summary>Gets the string URL of the parent object of the specified object in the source site collection.</summary>
	/// <returns>Returns a string representation of the URL.</returns>
	public string SourceUrl => m_sourceUrl;

	/// <summary>Gets the string URL of the parent object of the specified object in the target site collection.</summary>
	/// <returns>Returns a string representation of the URL.</returns>
	public string TargetUrl
	{
		get
		{
			if (m_targetUrlIdCallback != null)
			{
				m_targetUrlIdCallback(m_deployObject, out m_targetUrl, out m_targetId);
				m_targetUrlIdCallback = null;
				m_deployObject = null;
			}
			return m_targetUrl;
		}
	}

	/// <summary>Gets the unique identifier (GUID) for the source site collection.</summary>
	/// <returns>Returns a GUID for the source site collection.</returns>
	public Guid SourceId => m_sourceId;

	/// <summary>Gets the unique identifier (GUID) for the target site collection.</summary>
	/// <returns>Returns a GUID for the target site collection.</returns>
	public Guid TargetId
	{
		get
		{
			if (m_targetUrlIdCallback != null)
			{
				m_targetUrlIdCallback(m_deployObject, out m_targetUrl, out m_targetId);
				m_targetUrlIdCallback = null;
				m_deployObject = null;
			}
			return m_targetId;
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentObjectType" /> of the import object.</summary>
	/// <returns>Returns a <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentObjectType" /> enumeration value.</returns>
	public SPDeploymentObjectType Type => m_type;

	/// <summary>Creates a new instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPObjectImportedEventArgs" /> class that includes type information and also source and target identifiers and locations.</summary>
	/// <param name="type">The  <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentObjectType" /> for the import object.</param>
	/// <param name="sourceUrl">The string URL of the parent object of the specified object in the source site collection.</param>
	/// <param name="targetUrl">The string URL of the parent object of the specified object in the target site collection.</param>
	/// <param name="sourceId">Unique identifier (GUID) for the source site collection.</param>
	/// <param name="tagetId">Unique identifier (GUID) for the target site collection.</param>
	public SPObjectImportedEventArgs(SPDeploymentObjectType type, string sourceUrl, string targetUrl, Guid sourceId, Guid tagetId)
	{
		m_sourceUrl = sourceUrl;
		m_targetUrl = targetUrl;
		m_sourceId = sourceId;
		m_targetId = tagetId;
		m_type = type;
	}

	internal SPObjectImportedEventArgs(SPDeploymentObjectType type, DeploymentObject deployObject, TargetURLAndIdCallback callback)
	{
		m_sourceUrl = deployObject.Url;
		m_targetUrl = null;
		m_sourceId = deployObject.Id;
		m_targetId = Guid.Empty;
		m_type = type;
		m_deployObject = deployObject;
		m_targetUrlIdCallback = callback;
	}
}

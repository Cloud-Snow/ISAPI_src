using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Deployment;

/// <summary>Encapsulates event data for the specified deployment operation.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDeploymentEventArgs : EventArgs
{
	private int m_objectsProcessed;

	private int m_objectsTotal;

	private SPDeploymentStatus m_status;

	private string m_tempDirectoryPath;

	private SPImportObjectCollection m_rootObjects;

	/// <summary>Gets an integer that specifies the number of deployment objects that are currently processed.</summary>
	/// <returns>Returns an integer that represents the number of objects.</returns>
	public int ObjectsProcessed => m_objectsProcessed;

	/// <summary>Gets an integer that specifies the total number of deployment objects in the current deployment operation.</summary>
	/// <returns>Returns an integer that represents the number of objects.</returns>
	public int ObjectsTotal => m_objectsTotal;

	/// <summary>Gets a <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentStatus" /> enumeration value that specifies the current status of the deployment operation.</summary>
	/// <returns>Returns a <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentStatus" /> enumeration value.</returns>
	public SPDeploymentStatus Status => m_status;

	/// <summary>Gets a string representation of the fully qualified file path to the temporary directory where the uncompressed contents of the deployment package files are stored.</summary>
	/// <returns>Returns a string representation of the temporary directory file path.</returns>
	public string TempDirectoryPath => m_tempDirectoryPath;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.Deployment.SPImportObjectCollection" /> that contains the root objects - that is, objects for whom there are no parent objects.</summary>
	/// <returns>Returns an instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPImportObjectCollection" /> object.</returns>
	public SPImportObjectCollection RootObjects
	{
		get
		{
			if (m_rootObjects == null)
			{
				m_rootObjects = new SPImportObjectCollection();
			}
			return m_rootObjects;
		}
	}

	/// <summary>Creates a new instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentEventArgs" /> class with the deployment status, information about object numbers, and directory path.</summary>
	/// <param name="status">Provides a <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentStatus" /> enumeration value that specifies the current status of the deployment operation.</param>
	/// <param name="objectsProcessed">Integer that specifies the number of deployment objects that are currently processed.</param>
	/// <param name="objectsTotal">Integer that specifies the total number of deployment objects in the current deployment operation.</param>
	/// <param name="tempDirectoryPath">String representation of the fully qualified file path to the temporary directory where the uncompressed contents of the deployment package files are stored.</param>
	public SPDeploymentEventArgs(SPDeploymentStatus status, int objectsProcessed, int objectsTotal, string tempDirectoryPath)
	{
		m_objectsTotal = objectsTotal;
		m_objectsProcessed = objectsProcessed;
		m_status = status;
		m_tempDirectoryPath = tempDirectoryPath;
	}

	/// <summary>Creates a new instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentEventArgs" /> class with the deployment status, information about object numbers, and directory path. This method also adds the collection of root objects to the deployment package.</summary>
	/// <param name="status">Provides a <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentStatus" /> enumeration value that specifies the current status of the deployment operation.</param>
	/// <param name="objectsProcessed">Integer that specifyies the number of deployment objects that are currently processed.</param>
	/// <param name="objectsTotal">Integer that specifies the total number of deployment objects in the current deployment operation.</param>
	/// <param name="tempDirectoryPath">String representation of the fully qualified file path to the temporary directory where the uncompressed contents of the deployment package files are stored.</param>
	/// <param name="rootObjects">Specifies the <see cref="T:Microsoft.SharePoint.Deployment.SPImportObjectCollection" /> that contains the root objects - that is, objects for which there are no parent objects exported.</param>
	public SPDeploymentEventArgs(SPDeploymentStatus status, int objectsProcessed, int objectsTotal, string tempDirectoryPath, SPImportObjectCollection rootObjects)
	{
		m_objectsTotal = objectsTotal;
		m_objectsProcessed = objectsProcessed;
		m_status = status;
		m_tempDirectoryPath = tempDirectoryPath;
		m_rootObjects = rootObjects;
	}
}

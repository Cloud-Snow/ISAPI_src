using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Provides information about a custom, non-database, Windows SharePoint Services 3.0 content component to the Windows SharePoint Services VSS Writer service. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPVssComponentDefinition
{
	private Guid m_id;

	private string m_name;

	private string m_path;

	private string m_desc;

	private string m_server;

	private string m_dependencyPath;

	/// <summary>The ID of the custom VSS writer that you create to make shadow copies of your custom non-database content component.</summary>
	/// <returns>A <see cref="T:System.Guid" /> that represents the ID of your custom VSS writer.</returns>
	public virtual Guid WriterId => m_id;

	/// <summary>The name of the server that hosts the component. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the server.</returns>
	public virtual string ServerName => m_server;

	/// <summary>Gets the path to the custom VSS writer that you create to make shadow copies of your custom non-database content component. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the path to the custom VSS writer.</returns>
	public virtual string Path => m_path;

	/// <summary>Gets the name of the component that will be reported to the Windows SharePoint Services VSS Writer service. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the component.</returns>
	public string ComponentName => m_name;

	/// <summary>Gets the description of the component that will be reported to the Windows SharePoint Services VSS Writer service. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the description of the component.</returns>
	public virtual string Description => m_desc;

	public virtual string DependencyPath => m_dependencyPath;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPVssComponentDefinition" /> class. </summary>
	/// <param name="id">The <see cref="T:System.Guid" /> ID of the VSS Writer on which the content component depends.</param>
	/// <param name="server">The server where the non-database content component is located.</param>
	/// <param name="path">The dependency path.</param>
	/// <param name="name">The name of the component that will be reported to the Windows SharePoint Services VSS Writer service.</param>
	/// <param name="description">The description of the component that will be reported to the Windows SharePoint Services VSS Writer service.</param>
	public SPVssComponentDefinition(Guid id, string server, string path, string name, string description)
	{
		m_id = id;
		m_name = name;
		m_path = path;
		m_server = server;
		m_desc = description;
		m_dependencyPath = string.Empty;
	}

	public SPVssComponentDefinition(Guid id, string server, string path, string name, string description, string dependencyPath)
	{
		m_id = id;
		m_name = name;
		m_path = path;
		m_server = server;
		m_desc = description;
		m_dependencyPath = dependencyPath;
	}
}

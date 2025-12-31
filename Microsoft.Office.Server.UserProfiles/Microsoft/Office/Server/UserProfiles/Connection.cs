using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.ResourceManagement.WebServices;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a connection to a data source for a user profile.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public abstract class Connection
{
	protected ConnectionManager ds;

	/// <summary>The System.Type object that represents the connection type.</summary>
	private ConnectionType type;

	private string displayName;

	private bool changed;

	private PropertyMapCollection m_propertyMappings;

	internal MAConfiguration originalMaConfiguration;

	public ConnectionManager Parent => ds;

	/// <summary>Gets the type of the connection.</summary>
	/// <returns>A System.Type object that represents the connection type.</returns>
	public ConnectionType Type => type;

	public bool IsDirectoryService => type != ConnectionType.BusinessDataCatalog;

	internal MAConfiguration MAConfiguration => originalMaConfiguration;

	internal abstract string DisplayNamePrefix { get; }

	public string DisplayName => displayName;

	protected internal bool Changed
	{
		get
		{
			return changed;
		}
		set
		{
			changed = value;
		}
	}

	public PropertyMapCollection PropertyMapping
	{
		get
		{
			if (type == ConnectionType.ActiveDirectoryImport)
			{
				return null;
			}
			if (m_propertyMappings == null)
			{
				m_propertyMappings = new PropertyMapCollection(this);
			}
			return m_propertyMappings;
		}
	}

	internal DSML DSML => DSML.Deserialize(MAConfiguration.Schema);

	internal List<ExportFlow> MAExportAttributeFlow => MAConfiguration.ExportAttributeFlow;

	internal virtual void SetProjectionType(ProjectionType projectionType)
	{
	}

	internal Connection(ConnectionManager ds, ConnectionType type, MAConfiguration maConfiguration)
	{
		this.ds = ds;
		this.type = type;
		originalMaConfiguration = maConfiguration;
		string text = ((ResourceManager)maConfiguration)["DisplayName"].ReadValueAsString();
		int num = text.IndexOf('-');
		checked
		{
			if (num == "MOSS-".Length - 1)
			{
				displayName = "MOSS";
			}
			else
			{
				displayName = text.Substring(num + 1);
			}
		}
	}

	internal Connection(ConnectionManager ds, ConnectionType type, string displayName)
	{
		this.ds = ds;
		this.type = type;
		changed = true;
		if (string.IsNullOrEmpty(displayName))
		{
			throw new InvalidValueException(StringResourceManager.GetString("Exception_DataSource_cs2"));
		}
		displayName = displayName.Trim();
		if (string.IsNullOrEmpty(displayName))
		{
			throw new InvalidValueException(StringResourceManager.GetString("Exception_DataSource_cs2"));
		}
		this.displayName = displayName;
	}

	public virtual void Update()
	{
		Parent.AdminCheck("Access denied! Only site admin can update Datasource.");
		bool isNew = originalMaConfiguration == null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			UpdateInternal();
			if (isNew)
			{
				Microsoft.Office.Server.UserProfiles.UserProfileImportJob userProfileImportJob = Parent.UserProfileApplicationProxy.UserProfileApplication.GetJob<Microsoft.Office.Server.UserProfiles.UserProfileImportJob>();
				while (true)
				{
					bool flag = userProfileImportJob.RunAsFullImport.Add(DisplayName);
					bool flag2 = userProfileImportJob.RunAsFullSync.Add(DisplayName);
					try
					{
						if (flag || flag2)
						{
							userProfileImportJob.Update();
						}
						break;
					}
					catch (SPUpdatedConcurrencyException)
					{
						userProfileImportJob = (Microsoft.Office.Server.UserProfiles.UserProfileImportJob)userProfileImportJob.Clone();
					}
				}
			}
		});
		changed = false;
	}

	internal abstract void UpdateInternal();

	public virtual void Delete()
	{
		if (originalMaConfiguration != null)
		{
			((ResourceManager)originalMaConfiguration).DeleteResource();
		}
		Microsoft.Office.Server.UserProfiles.UserProfileImportJob userProfileImportJob = Parent.UserProfileApplicationProxy.UserProfileApplication.GetJob<Microsoft.Office.Server.UserProfiles.UserProfileImportJob>();
		while (true)
		{
			bool flag = userProfileImportJob.RunAsFullImport.Remove(DisplayName);
			bool flag2 = userProfileImportJob.RunAsFullSync.Remove(DisplayName);
			try
			{
				if (flag || flag2)
				{
					userProfileImportJob.Update();
				}
			}
			catch (SPUpdatedConcurrencyException)
			{
				userProfileImportJob = (Microsoft.Office.Server.UserProfiles.UserProfileImportJob)userProfileImportJob.Clone();
				continue;
			}
			break;
		}
		Parent.LoadConnections();
	}

	public override bool Equals(object obj)
	{
		if (obj is Connection connection)
		{
			return connection.DisplayName == DisplayName;
		}
		return false;
	}

	public override int GetHashCode()
	{
		return displayName.GetHashCode();
	}
}

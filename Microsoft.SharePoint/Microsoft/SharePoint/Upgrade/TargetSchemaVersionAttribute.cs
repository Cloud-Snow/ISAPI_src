using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides a definition for an attribute that can be used to define the target schema version of a concrete <see cref="T:Microsoft.SharePoint.Upgrade.SPAction" /> object.</summary>
[AttributeUsage(AttributeTargets.Class)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class TargetSchemaVersionAttribute : Attribute, IComparable
{
	private string m_strFromBuild;

	private string m_strToBuild;

	private Version m_verSchema;

	private Version m_verFromBuild;

	private Version m_verToBuild;

	public bool BreaksSerialization { get; set; }

	/// <summary>Gets the target schema version of the upgrade.</summary>
	/// <returns>A System.Version object that represents the target schema version.</returns>
	public Version TargetSchemaVersion => m_verSchema;

	public string Schema
	{
		get
		{
			return m_verSchema.ToString();
		}
		set
		{
			m_verSchema = new Version(value);
		}
	}

	internal Version FromBuildVersion
	{
		get
		{
			if (m_verFromBuild == null && FromBuild != null)
			{
				m_verFromBuild = new Version(FromBuild);
			}
			return m_verFromBuild;
		}
	}

	internal Version ToBuildVersion
	{
		get
		{
			if (m_verToBuild == null && ToBuild != null)
			{
				m_verToBuild = new Version(ToBuild);
			}
			return m_verToBuild;
		}
	}

	/// <summary>Gets or sets a string that specifies the first build version for which the target schema version is effective.</summary>
	/// <returns>A string that contains the first build version for which the target schema version is effective.</returns>
	public string FromBuild
	{
		get
		{
			return m_strFromBuild;
		}
		set
		{
			m_strFromBuild = value;
		}
	}

	/// <summary>Gets or sets a string that specifies the last build version for which the target schema version is effective.</summary>
	/// <returns>A string that contains the last build version for which the target schema version is effective.</returns>
	public string ToBuild
	{
		get
		{
			return m_strToBuild;
		}
		set
		{
			m_strToBuild = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.TargetSchemaVersionAttribute" /> class based on the specified version.</summary>
	/// <param name="version">A string that contains a representation of the schema version.</param>
	public TargetSchemaVersionAttribute(string version)
	{
		m_verSchema = new Version(version);
	}

	internal TargetSchemaVersionAttribute()
	{
	}

	/// <summary>Compares the <see cref="T:Microsoft.SharePoint.Upgrade.TargetSchemaVersionAttribute" /> object to a specified object.</summary>
	/// <returns>The following table shows possible return values. Return valueDescriptionLess than 0TargetSchemaVersionAttribute object is less than the specified object.0TargetSchemaVersionAttribute object is equal to the specified object.Greater than 0TargetSchemaVersionAttribute object is greater than the specified object.</returns>
	/// <param name="obj">An object representing the object that will be compared to the <see cref="T:Microsoft.SharePoint.Upgrade.TargetSchemaVersionAttribute" /> object.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public int CompareTo(object obj)
	{
		if (obj == null)
		{
			throw new ArgumentNullException("obj");
		}
		if (typeof(TargetSchemaVersionAttribute).IsAssignableFrom(obj.GetType()))
		{
			TargetSchemaVersionAttribute targetSchemaVersionAttribute = (TargetSchemaVersionAttribute)obj;
			return TargetSchemaVersion.CompareTo(targetSchemaVersionAttribute.TargetSchemaVersion);
		}
		return TargetSchemaVersion.CompareTo(obj);
	}

	/// <summary>Used to compare the schema versions of the database that will be upgraded. </summary>
	/// <returns>true if the specified object is equal to the current object; otherwise, false.</returns>
	/// <param name="obj">An object representing the schema version that will be compared with the current schema version.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool Equals(object obj)
	{
		if (!(obj is TargetSchemaVersionAttribute))
		{
			return false;
		}
		return CompareTo(obj) == 0;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override int GetHashCode()
	{
		return TargetSchemaVersion.GetHashCode();
	}

	/// <param name="v1"></param>
	/// <param name="v2"></param>
	public static bool operator <(TargetSchemaVersionAttribute v1, TargetSchemaVersionAttribute v2)
	{
		return v1.CompareTo(v2) < 0;
	}

	/// <param name="v1"></param>
	/// <param name="v2"></param>
	public static bool operator >(TargetSchemaVersionAttribute v1, TargetSchemaVersionAttribute v2)
	{
		return v1.CompareTo(v2) > 0;
	}
}

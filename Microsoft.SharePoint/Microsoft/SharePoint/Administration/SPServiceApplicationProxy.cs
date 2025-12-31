using System.Configuration;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[Guid("CF95E84F-06C4-4983-BB4F-86DD7B45D1F4")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPServiceApplicationProxy : SPPersistedUpgradableObject
{
	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPAdministrationLink" />.</returns>
	public virtual SPAdministrationLink ManageLink => null;

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPAdministrationLink" />.</returns>
	public virtual SPAdministrationLink PropertiesLink => null;

	protected SPServiceApplicationProxy()
	{
	}

	/// <param name="name"></param>
	/// <param name="serviceProxy"></param>
	protected SPServiceApplicationProxy(string name, SPServiceProxy serviceProxy)
		: base(name, serviceProxy)
	{
		base.Status = SPObjectStatus.Disabled;
	}

	public override void Provision()
	{
		base.Provision();
		base.Status = SPObjectStatus.Online;
		Update();
	}

	public override void Delete()
	{
		base.Farm.ServiceApplicationProxyGroups.Remove(this);
		base.Delete();
	}

	public sealed override void Unprovision()
	{
		Unprovision(deleteData: false);
	}

	/// <param name="deleteData"></param>
	public virtual void Unprovision(bool deleteData)
	{
		base.Unprovision();
		base.Status = SPObjectStatus.Disabled;
		Update();
	}

	/// <returns>Returns <see cref="T:System.Configuration.Configuration" />.</returns>
	/// <param name="filePath"></param>
	protected virtual Configuration OpenClientConfiguration(string filePath)
	{
		return ClientConfigurationManager.OpenClientConfiguration(filePath, base.Name);
	}
}

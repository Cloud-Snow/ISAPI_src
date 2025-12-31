using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPWebServer" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPWebServerCollection : SPBaseCollection
{
	private List<SPWebServer> m_FrontEndServers;

	/// <summary>Gets the Web server object at the specified index in the collection. In C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.Administration.SPWebServerCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPWebServer" /> object that represents the Web server.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPWebServer this[int index] => m_FrontEndServers[index];

	internal override bool IsDirty => false;

	/// <summary>Gets the number of Web server objects in the collection. </summary>
	/// <returns>A 32-bit integer that indicates the number of Web servers.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_FrontEndServers.Count;
		}
	}

	internal SPWebServerCollection()
	{
		m_FrontEndServers = new List<SPWebServer>();
		SPWebService value = SPFarm.Local.Services.GetValue<SPWebService>(string.Empty);
		foreach (SPServiceInstance instance in value.Instances)
		{
			m_FrontEndServers.Add(new SPWebServer(instance.Server.Id));
		}
	}

	/// <summary>Deletes the Web server object with the specified name from the collection.</summary>
	/// <param name="strName">A string that contains the name of the Web server.</param>
	public void Delete(string strName)
	{
		SPServer sPServer = SPFarm.Local.Servers[strName];
		if (sPServer != null)
		{
			sPServer.Delete();
		}
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
	}
}

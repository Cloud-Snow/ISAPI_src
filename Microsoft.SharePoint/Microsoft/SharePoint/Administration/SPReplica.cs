namespace Microsoft.SharePoint.Administration;

public class SPReplica
{
	private SPAvailabilityGroup Group;

	private string m_name;

	public string Name => m_name;

	public bool Synchronous => Group.ReplicaIsSynchronous(Name);

	public SPReplica(string name, SPAvailabilityGroup parent)
	{
		m_name = name;
		Group = parent;
	}
}

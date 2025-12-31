using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.Office.Server.Search.Connector.BDC;

internal class LobSystemInstance : IContainer, IIndexableItem, IDisposable
{
	private INamingContainer namingContainer;

	private ILobSystemInstance lobSystemInstance;

	public string Title => string.Empty;

	public Uri DisplayUri => namingContainer.GetDisplayUri(lobSystemInstance);

	public string Author => null;

	public DateTime? LastModifiedTime => DateTime.Now;

	public bool UsesPluggableAuthentication => false;

	public Guid? PropertySet => namingContainer.PropertySet;

	internal LobSystemInstance(ILobSystemInstance lobSystemInstance, INamingContainer namingContainer)
	{
		Util.EnsureNotNull("namingContainer", namingContainer);
		Util.EnsureNotNull("lobSystemInstance", lobSystemInstance);
		this.namingContainer = namingContainer;
		this.lobSystemInstance = lobSystemInstance;
	}

	public byte[] GetSecurityDescriptor()
	{
		return null;
	}

	public void Dispose()
	{
	}

	public IEnumerator<IItemInfo> Enumerate(bool idsOnly)
	{
		IList<IMethodInstance> list = new List<IMethodInstance>();
		foreach (IEntity entity in lobSystemInstance.GetLobSystem().GetEntities())
		{
			foreach (KeyValuePair<string, IMethodInstance> methodInstance in entity.GetMethodInstances(MethodInstanceType.Finder))
			{
				if (Util.HasProperty("RootFinder", methodInstance.Value))
				{
					list.Add(methodInstance.Value);
				}
			}
		}
		if (list.Count > 0)
		{
			return EnumerateRoots(list);
		}
		return EnumerateEntities();
	}

	public IList<IField> GetFields()
	{
		return null;
	}

	private IEnumerator<IItemInfo> EnumerateRoots(IList<IMethodInstance> rootFinders)
	{
		foreach (IMethodInstance mi in rootFinders)
		{
			IEntity entity = mi.GetMethod().GetDataClass() as IEntity;
			yield return new EntityLink(entity, lobSystemInstance, namingContainer);
		}
	}

	private IEnumerator<IItemInfo> EnumerateEntities()
	{
		foreach (IEntity entity in lobSystemInstance.GetLobSystem().GetEntities())
		{
			IMethodInstance idEnumerator = Util.GetStereoType(entity, MethodInstanceType.IdEnumerator, throwIfNotFound: false);
			IMethodInstance specificFinder = Util.GetStereoType(entity, MethodInstanceType.SpecificFinder, throwIfNotFound: false);
			if (idEnumerator != null)
			{
				if (specificFinder == null)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_SpecificFinderNotFound, CultureInfo.InvariantCulture), new object[2] { entity.Name, lobSystemInstance.Name }));
				}
				yield return new EntityLink(entity, lobSystemInstance, namingContainer);
			}
		}
	}
}

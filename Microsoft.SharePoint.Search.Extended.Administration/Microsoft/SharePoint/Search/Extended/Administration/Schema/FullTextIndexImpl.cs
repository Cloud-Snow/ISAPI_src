using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class FullTextIndexImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, FullTextIndex
{
	private readonly bool deleteDisallowed;

	private readonly string name;

	private bool isdefault;

	private readonly long ID;

	public string Name => name;

	public string Description { get; set; }

	public bool StemmingEnabled { get; set; }

	public bool isDefault => isdefault;

	public bool DeleteDisallowed => deleteDisallowed;

	public FullTextIndexImpl(FullTextIndexDTO dto, ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
		name = dto.Name;
		deleteDisallowed = dto.DeleteDisallowed;
		Description = dto.Description;
		StemmingEnabled = dto.StemmingEnabled;
		isdefault = dto.isDefault;
		ID = dto.Id;
	}

	public void MakeDefault()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.MakeDefaultFullTextIndex(Name);
		});
		isdefault = true;
	}

	public void Delete()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.DeleteFullTextIndex(Name);
		});
	}

	public void Update()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.UpdateFullTextIndex(new FullTextIndexDTO(this)
			{
				Id = ID
			});
		});
	}

	public IEnumerable<ManagedProperty> GetMappingsForLevel(int importanceLevel)
	{
		IList<ManagedProperty> list = new List<ManagedProperty>();
		IList<ManagedPropertyDTO> list2 = interceptor.Execute(() => base.Service.GetMappingsForLevel(ID, importanceLevel));
		foreach (ManagedPropertyDTO item in list2)
		{
			list.Add(new ManagedPropertyImpl(item, serviceLocator));
		}
		return list;
	}

	public override bool Equals(object obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (obj.GetType() != typeof(FullTextIndexImpl))
		{
			return false;
		}
		return Equals((FullTextIndexImpl)obj);
	}

	public bool Equals(FullTextIndexImpl obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (obj.deleteDisallowed.Equals(deleteDisallowed) && object.Equals(obj.name, name) && obj.isdefault.Equals(isdefault) && obj.ID == ID && object.Equals(obj.Description, Description))
		{
			return obj.StemmingEnabled.Equals(StemmingEnabled);
		}
		return false;
	}

	public override int GetHashCode()
	{
		int hashCode = deleteDisallowed.GetHashCode();
		hashCode = (hashCode * 397) ^ ((name != null) ? name.GetHashCode() : 0);
		hashCode = (hashCode * 397) ^ isdefault.GetHashCode();
		hashCode = (hashCode * 397) ^ ID.GetHashCode();
		hashCode = (hashCode * 397) ^ ((Description != null) ? Description.GetHashCode() : 0);
		return (hashCode * 397) ^ StemmingEnabled.GetHashCode();
	}
}

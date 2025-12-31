using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class ManagedPropertyBoostComponentImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, ManagedPropertyBoostComponent
{
	private readonly long RankProfileId;

	private readonly string ManagedPropertyName;

	private readonly long ID;

	public ManagedProperty ManagedPropertyReference
	{
		get
		{
			ManagedPropertyDTO dto = interceptor.Execute(() => base.Service.GetManagedProperty(ManagedPropertyName));
			return new ManagedPropertyImpl(dto, serviceLocator);
		}
	}

	public string BoostValue { get; set; }

	public ManagedPropertyBoostComponentImpl(long RankProfileId, ManagedPropertyBoostComponentDTO dto, ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
		this.RankProfileId = RankProfileId;
		ManagedPropertyName = dto.ManagedPropertyName;
		BoostValue = dto.BoostValue;
		ID = dto.Id;
	}

	public void Update()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.UpdateManagedPropertyBoostComponent(RankProfileId, new ManagedPropertyBoostComponentDTO(BoostValue, ManagedPropertyReference.Name)
			{
				Id = ID
			});
		});
	}

	public void Delete()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.DeleteManagedPropertyBoostComponent(RankProfileId, new ManagedPropertyBoostComponentDTO(BoostValue, ManagedPropertyReference.Name)
			{
				Id = ID
			});
		});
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
		if (obj.GetType() != typeof(ManagedPropertyBoostComponentImpl))
		{
			return false;
		}
		return Equals((ManagedPropertyBoostComponentImpl)obj);
	}

	public bool Equals(ManagedPropertyBoostComponentImpl obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (obj.RankProfileId == RankProfileId && object.Equals(obj.ManagedPropertyName, ManagedPropertyName))
		{
			return object.Equals(obj.BoostValue, BoostValue);
		}
		return false;
	}

	public override int GetHashCode()
	{
		int hashCode = RankProfileId.GetHashCode();
		hashCode = (hashCode * 397) ^ ((ManagedPropertyName != null) ? ManagedPropertyName.GetHashCode() : 0);
		return (hashCode * 397) ^ ((BoostValue != null) ? BoostValue.GetHashCode() : 0);
	}
}

using System;
using System.Collections.Generic;
using System.ServiceModel;
using System.Web;
using Microsoft.Office.ServiceInfrastructure.Runtime.EnvironmentAdapters;
using Microsoft.Office.Web.Common;

namespace Microsoft.Office.ConversionServices.Local.Environment;

internal sealed class ServiceInstanceFinderAdapter : IServiceInstanceFinderAdapter
{
	string IServiceInstanceFinderAdapter.MachineFunction
	{
		get
		{
			Log.ShipAssertTag(1832021354u, Log.Category.Generic, false, "Unimplemented property called");
			throw new NotImplementedException();
		}
	}

	string IServiceInstanceFinderAdapter.MachineId
	{
		get
		{
			Log.ShipAssertTag(1832021355u, Log.Category.Generic, false, "Unimplemented property called");
			throw new NotImplementedException();
		}
	}

	string IServiceInstanceFinderAdapter.MachineCluster
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	string IServiceInstanceFinderAdapter.SliceName
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	internal ServiceInstanceFinderAdapter()
	{
	}

	void IServiceInstanceFinderAdapter.ConfigureServiceHost(ServiceHostBase serviceHost)
	{
		Log.ShipAssertTag(1832021350u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	List<ServiceInstance> IServiceInstanceFinderAdapter.FindAllServiceInstances()
	{
		Log.ShipAssertTag(1832021351u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	ServiceLoadBalancer IServiceInstanceFinderAdapter.GetLoadBalancerForService(OfficeServiceType serviceType)
	{
		Log.ShipAssertTag(1832021353u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	ServiceLoadBalancer IServiceInstanceFinderAdapter.GetLoadBalancerForServiceExcludingCurrentScaleUnit(OfficeServiceType serviceType)
	{
		Log.ShipAssertTag(4850587u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IServiceInstanceFinderAdapter.SetSoftAffinity(HttpContext context)
	{
		Log.ShipAssertTag(1832021356u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	ServiceInstance IServiceInstanceFinderAdapter.FindMachine(string machineId, OfficeServiceType serviceType)
	{
		throw new NotImplementedException();
	}

	bool IServiceInstanceFinderAdapter.IsClusterLocal(string clusterId)
	{
		throw new NotImplementedException();
	}

	string IServiceInstanceFinderAdapter.GetClusterFqdn()
	{
		throw new NotImplementedException();
	}
}

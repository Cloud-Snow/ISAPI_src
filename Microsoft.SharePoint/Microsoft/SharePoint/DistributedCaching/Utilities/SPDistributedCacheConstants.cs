namespace Microsoft.SharePoint.DistributedCaching.Utilities;

internal class SPDistributedCacheConstants
{
	internal const string SPDistributedCacheClusterConfigDB = "SPVelocityConfigDB";

	internal const string SPDistributedCacheClusterName = "SPDistributedCacheCluster";

	internal const string SPDistributedCacheClusterProviderName = "SPDistributedCacheClusterProvider";

	internal const int SPCachePort = 22233;

	internal const int SPClusterPort = 22234;

	internal const int SPArbitrationPort = 22235;

	internal const int SPReplicationPort = 22236;

	internal const string SPDistributedCacheServiceAccount = "NT Authority\\Network Service";

	internal const string VelocityConfigRegKeyPath = "SOFTWARE\\Microsoft\\AppFabric\\V1.0\\Configuration";

	internal const string VelocityProvidersRegKeyPath = "SOFTWARE\\Microsoft\\AppFabric\\V1.0\\Providers\\AppFabricCaching\\";

	internal const string VelocityFeatureInstallRegKeyPath = "SOFTWARE\\Microsoft\\AppFabric\\V1.0\\Features\\";

	internal const string VelocityInstallRegKeyPath = "SOFTWARE\\Microsoft\\AppFabric\\V1.0\\";

	internal const string VelocityFirewallRuleTcpIn = "AppFabric Caching Service (TCP-In)";

	internal const string VelocityFirewallRuleTcpOut = "AppFabric Caching Service (TCP-Out)";

	internal const string VelocityFirewallRemoteSvcRPC = "Remote Service Management (RPC)";

	internal const string VelocityFirewallRemoteSvcRPCEPMAP = "Remote Service Management (RPC-EPMAP)";

	internal const string VelocityFirewallRemoteSvcNPIn = "Remote Service Management (NP-In)";

	internal const string VelocityWindowsServiceName = "AppFabricCachingService";

	internal const string SP_END_CLIENT_VERSION = "3";

	internal const string ReservedPortsRegKeyPath = "SYSTEM\\CurrentControlSet\\Services\\Tcpip\\Parameters\\";

	internal const string ReservedPorts = "ReservedPorts";

	internal const string CredentialSettingsName = "DistributedCache";
}

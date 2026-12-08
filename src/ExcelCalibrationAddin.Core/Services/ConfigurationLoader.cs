using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelCalibrationAddin.Core.Models;
using Newtonsoft.Json;

namespace ExcelCalibrationAddin.Core.Services
{
    public sealed class ConfigurationLoader
    {
        public PluginConfiguration Load(string configFilePath)
        {
            var configurationPath = FindConfigurationPath(configFilePath);
            var configuration = new PluginConfiguration();
            if (!string.IsNullOrWhiteSpace(configurationPath))
            {
                var content = File.ReadAllText(configurationPath);
                configuration = JsonConvert.DeserializeObject<PluginConfiguration>(content) ?? new PluginConfiguration();
            }

            return Normalize(configuration);
        }

        public string ExpandPath(string path)
        {
            return Environment.ExpandEnvironmentVariables(path ?? string.Empty);
        }

        private static string FindConfigurationPath(string configFilePath)
        {
            var candidates = new List<string>();

            if (!string.IsNullOrWhiteSpace(configFilePath))
            {
                candidates.Add(configFilePath);
            }

            var baseDirectory = AppDomain.CurrentDomain.BaseDirectory;
            if (!string.IsNullOrWhiteSpace(baseDirectory))
            {
                candidates.Add(Path.Combine(baseDirectory, "appsettings.json"));
                candidates.Add(Path.Combine(baseDirectory, "appsettings.example.json"));
            }

            var assemblyDirectory = Path.GetDirectoryName(typeof(ConfigurationLoader).Assembly.Location);
            if (!string.IsNullOrWhiteSpace(assemblyDirectory))
            {
                candidates.Add(Path.Combine(assemblyDirectory, "appsettings.json"));
                candidates.Add(Path.Combine(assemblyDirectory, "appsettings.example.json"));
            }

            candidates.Add(Path.Combine(Directory.GetCurrentDirectory(), "appsettings.json"));
            candidates.Add(Path.Combine(Directory.GetCurrentDirectory(), "appsettings.example.json"));

            return candidates.FirstOrDefault(File.Exists);
        }

        private PluginConfiguration Normalize(PluginConfiguration configuration)
        {
            if (configuration == null)
            {
                configuration = new PluginConfiguration();
            }

            if (configuration.Cache == null)
            {
                configuration.Cache = new CacheConfiguration();
            }

            if (configuration.Generation == null)
            {
                configuration.Generation = new GenerationConfiguration();
            }

            if (string.IsNullOrWhiteSpace(configuration.Cache.SqliteFile))
            {
                configuration.Cache.SqliteFile = new CacheConfiguration().SqliteFile;
            }

            configuration.Cache.SqliteFile = ExpandPath(configuration.Cache.SqliteFile);
            if (configuration.Automation == null) configuration.Automation = new AutomationConfiguration();
            if (string.IsNullOrWhiteSpace(configuration.Automation.Token) && !string.IsNullOrWhiteSpace(configuration.Automation.ProtectedToken))
                configuration.Automation.Token = ProtectedSecretStore.Unprotect(configuration.Automation.ProtectedToken);
            configuration.Generation = new GenerationConfigurationStore(this).Normalize(configuration.Generation);
            return configuration;
        }

    }
}

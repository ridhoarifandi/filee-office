// Versi kita (bukan bagian Filee resmi): dengan FILEE_UJI_CEPAT=1 uji tidak memakai program yang terpasang di PC, terutama
// FFmpeg. Uji videonya sendiri butuh belasan menit prosesor penuh, dan tidak menyentuh tambahan kita.

using System.Runtime.CompilerServices;
using Filee.Engines.Infrastructure;

namespace Filee.Engines.Tests;

internal static class UjiCepat
{
#pragma warning disable CA2255 // initializer in a library: this is a test assembly
    [ModuleInitializer]
    internal static void Pasang()
    {
        if (Environment.GetEnvironmentVariable("FILEE_UJI_CEPAT") == "1")
            EngineEnvironment.SearchSystem = false;
    }
}

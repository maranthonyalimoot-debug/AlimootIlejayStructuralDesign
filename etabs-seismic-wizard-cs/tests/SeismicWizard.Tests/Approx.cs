// Approx.cs - "equal within a tiny rounding tolerance", like pytest.approx in the Python tests.
//
// Used by: Nscp2015Tests.cs (and any test that compares calculated numbers).
//
//     Approx.Equal(0.528, Nscp2015.CaCoefficient("SD", 0.4, 1.2));             // relative 1e-6
//     Approx.Equal(0.04876, Nscp2015.CtFtToSi(0.020), absolute: 1e-4);        // within ± 0.0001
//
// Why: 0.1 + 0.2 is 0.30000000000000004 in a computer, so == is too strict for calculated numbers.

namespace SeismicWizard.Tests;

public static class Approx
{
    /// <summary>Passes when |actual - expected| is within the tolerance:
    /// absolute given -> that absolute tolerance; otherwise `relative` x |expected| (at least 1e-12).</summary>
    public static void Equal(double expected, double? actual, double relative = 1e-6, double? absolute = null)
    {
        Assert.NotNull(actual);
        double tolerance = absolute ?? Math.Max(relative * Math.Abs(expected), 1e-12);
        double difference = Math.Abs(actual!.Value - expected);
        Assert.True(difference <= tolerance,
            $"Expected {expected} ± {tolerance}, but got {actual.Value} (difference {difference}).");
    }
}

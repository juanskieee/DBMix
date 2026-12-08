using System;

namespace DB_MixPage
{
    public static class RestingTimeValidation
    {
        // Preserve the existing per-machine QC rule; confirm any policy changes with QC.
        public static bool RequiresQcReview(TimeSpan elapsed, bool secondMachine)
        {
            return elapsed.Hours > 5 || elapsed.Days > (secondMachine ? 0 : 5);
        }
    }
}

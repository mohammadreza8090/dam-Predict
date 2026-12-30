# Dam Instrument Behavior Prediction WebApp

Updated static browser version.

Changes:
- Data overview shows Frequency, Dominant interval, Observations, and Auto period.
- Observed instrument time series is a separate large interactive chart.
- STL accepts exactly one integer period at a time.
- The automatic period is used as the initial STL period.
- Trend, Seasonal, and Residual are shown after the observed series.
- Removed the old multi-period input.
- Includes a self-contained seasonalDecomposition() function, eliminating the
  `seasonalDecomposition is not defined` error.
- No backend is required.

# P11: Electricity load and renewable energy in Europe

Big Data Analytics end-semester group project. We take six years of hourly electricity data for 10 European countries and analyse demand, solar and wind with Hadoop tools: HDFS for storage, MapReduce (Java), Pig and Hive for processing, and Python for the charts.

Dataset: Open Power System Data. 2020. Data Package Time series. Version 2020-10-06. https://doi.org/10.25832/time_series/2020-10-06

## Questions

1. Which country has the highest renewable share, and how has it changed over the years?
2. What does the daily load curve look like in summer and in winter?
3. When does wind generation peak, and does that line up with demand?
4. Which hours show the largest changes in load?
5. How strongly is solar generation related to load?

Renewable share = (solar + wind) / load.

## Team

| Member | GitHub | Part | Folders |
|---|---|---|---|
| Krishna Mungase | [krishmungase](https://github.com/krishmungase) | Setup, data preparation, HDFS, scale test | `setup/`, `env.sh`, `prep/`, `hdfs/`, `run_all.py` |
| Sakshi Deshmukh | [deshmukh-sakshi](https://github.com/deshmukh-sakshi) | MapReduce in Java | `mapreduce/` |
| Vaishnavi Bhosale | [Vaishnavi063](https://github.com/Vaishnavi063) | Pig and Hive | `pig/`, `hive/` |
| Snehal Mane | [Sneh913](https://github.com/Sneh913) | Charts, findings, report, slides | `charts/` |

## Requirements checklist

| Requirement | Where |
|---|---|
| HDFS: 3+ directories | 6 folders under `/energy`, `hdfs/hdfs_commands.sh` |
| HDFS: fsck output | `results/hdfs/05_fsck_*.txt` |
| HDFS: replication change | `setrep 2` and back, `results/hdfs/06_*.txt` |
| HDFS: non-default block size | full file uploaded again with 32 MB blocks (2 blocks instead of 1) |
| MapReduce: 2+ jobs in Java | `AvgLoadJob`, `RenewableShareJob` |
| MapReduce: Combiner | `SumCountCombiner`, `SumsCombiner` (shuffle 12.9 MB to 1.5 KB) |
| MapReduce: Partitioner or counters | both: `CountryPartitioner` and `EnergyCounters` |
| Pig: 6+ operators and built-in functions | 10 operators; SUM, MAX, AVG, COUNT, SUBSTRING, ToDate, GetHour |
| Hive: external table | `energy_raw_ext` |
| Hive: managed table | `energy_parquet` |
| Hive: partitioned table | `energy_by_year`, partitioned by year |
| Hive: Parquet or ORC | `energy_parquet` (Parquet), `energy_by_year` (ORC) |
| Hive: join with GROUP BY and aggregation | Q1 in `hive/02_analysis.sql` |
| 3+ charts from Hive or Pig output | 9 charts in `charts/` |
| Scale test with time and counters | `results/scale/scale_results.md` |

## How to run everything

After installing Hadoop, Pig and Hive:

```bash
cd ~/Desktop/BDA/P11-Energy
source env.sh
bash setup/start-hadoop.sh                    # start HDFS + YARN (jps shows 5 daemons)
bash setup/setup-hive.sh                      # first time only

# Step 1: data (not in git, 130 MB download)
mkdir -p data
curl -Lo data/time_series_60min_singleindex.csv \
  https://data.open-power-system-data.org/time_series/2020-10-06/time_series_60min_singleindex.csv
.venv/bin/python prep/reshape.py

bash hdfs/hdfs_commands.sh                    # Step 2
bash mapreduce/run_jobs.sh                    # Step 3
bash pig/run_pig.sh                           # Step 5
bash hive/run_hive.sh hive/01_tables.sql      # Steps 4 + 6
bash hive/run_hive.sh hive/02_analysis.sql
bash hive/export_results.sh
.venv/bin/python charts/make_charts.py        # Step 7
.venv/bin/python run_all.py                   # Step 8

bash setup/stop-hadoop.sh
```

## Folder layout

```text
P11-Energy/
  README.md        this file
  env.sh           source this first; puts all tools on PATH
  requirements.txt Python packages
  run_all.py       scale test (Step 8)
  setup/           Hadoop and Hive config, start/stop scripts
  prep/            reshape.py (wide CSV to long CSV)
  hdfs/            hdfs_commands.sh
  mapreduce/       Java Maven project, run_jobs.sh
  pig/             peak_and_daily.pig, run_pig.sh
  hive/            01_tables.sql, 02_analysis.sql, run and export scripts
  charts/          make_charts.py and the PNG charts
  results/         every output: CSVs, counters, logs, timing tables
  screenshots/     one folder per step (added by each member)
```

`data/` (the downloaded and reshaped CSVs) is not in git; anyone can rebuild it with the Step 1 commands.

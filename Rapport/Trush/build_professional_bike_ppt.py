import json
from pathlib import Path

import joblib
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from sklearn.metrics import mean_absolute_error, r2_score
from sklearn.model_selection import train_test_split
from xgboost import XGBRegressor


ROOT = Path(__file__).resolve().parent
DATA_PATH = ROOT / "hour.csv"
MEDIA_DIR = ROOT / "ppt_professional_media"
MEDIA_DIR.mkdir(exist_ok=True)

sns.set_theme(style="whitegrid", context="notebook")
plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "axes.titlesize": 16,
    "axes.labelsize": 11,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "figure.dpi": 140,
})


def save_fig(fig, name):
    path = MEDIA_DIR / name
    fig.savefig(path, bbox_inches="tight", dpi=180, facecolor="white")
    plt.close(fig)
    return str(path)


def load_data():
    df = pd.read_csv(DATA_PATH)
    df["dteday"] = pd.to_datetime(df["dteday"])
    season_map = {1: "Winter", 2: "Spring", 3: "Summer", 4: "Fall"}
    weather_map = {
        1: "Clear",
        2: "Mist / Cloudy",
        3: "Light rain/snow",
        4: "Heavy rain/snow",
    }
    weekday_map = {
        0: "Sun",
        1: "Mon",
        2: "Tue",
        3: "Wed",
        4: "Thu",
        5: "Fri",
        6: "Sat",
    }
    df["season_name"] = df["season"].map(season_map)
    df["weather_name"] = df["weathersit"].map(weather_map)
    df["weekday_name"] = df["weekday"].map(weekday_map)
    df["year"] = df["yr"].map({0: "2011", 1: "2012"})
    return df


def train_model(df):
    model_df = df.copy()
    model_df["Week_Number"] = model_df["dteday"].dt.isocalendar().week.astype(int)
    model_df = model_df.drop(
        [
            "dteday",
            "instant",
            "casual",
            "registered",
            "atemp",
            "season",
            "Week_Number",
            "season_name",
            "weather_name",
            "weekday_name",
            "year",
        ],
        axis=1,
    )
    X = model_df.drop("cnt", axis=1)
    y = model_df["cnt"]
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.2, random_state=42
    )
    model = XGBRegressor(
        n_estimators=500,
        learning_rate=0.05,
        max_depth=6,
        random_state=42,
        verbosity=0,
    )
    model.fit(X_train, y_train)
    pred = model.predict(X_test)
    joblib.dump(model, ROOT / "bike_model.pkl")
    return model, X_train, X_test, y_test, pred


def make_charts(df, model, X_train, y_test, pred):
    paths = {}

    corr_df = df.drop(
        columns=["dteday", "season_name", "weather_name", "weekday_name", "year"],
        errors="ignore",
    )
    fig, ax = plt.subplots(figsize=(10.5, 7.2))
    sns.heatmap(
        corr_df.corr(numeric_only=True),
        cmap="RdBu_r",
        center=0,
        vmin=-1,
        vmax=1,
        annot=True,
        fmt=".2f",
        linewidths=0.35,
        cbar_kws={"shrink": 0.8},
        ax=ax,
    )
    ax.set_title("Correlation matrix - hourly bike rentals", pad=14)
    paths["correlation"] = save_fig(fig, "01_correlation_matrix.png")

    fig, axes = plt.subplots(1, 3, figsize=(13, 4.4))
    for ax, feature, label in zip(
        axes,
        ["temp", "hum", "windspeed"],
        ["Normalized temperature", "Humidity", "Wind speed"],
    ):
        sample = df.sample(min(len(df), 3500), random_state=42)
        sns.regplot(
            data=sample,
            x=feature,
            y="cnt",
            ax=ax,
            scatter_kws={"alpha": 0.22, "s": 12, "color": "#2F6B8F"},
            line_kws={"color": "#B23A48", "linewidth": 2},
        )
        ax.set_title(label)
        ax.set_xlabel(label)
        ax.set_ylabel("Rentals" if ax is axes[0] else "")
    fig.suptitle("Continuous drivers vs rental demand", y=1.04, fontsize=17)
    paths["continuous"] = save_fig(fig, "02_continuous_drivers.png")

    fig, axes = plt.subplots(2, 3, figsize=(13, 7.2))
    cat_specs = [
        ("weather_name", "Weather"),
        ("hr", "Hour"),
        ("season_name", "Season"),
        ("weekday_name", "Weekday"),
        ("workingday", "Working day"),
        ("year", "Year"),
    ]
    orders = {
        "weather_name": ["Clear", "Mist / Cloudy", "Light rain/snow", "Heavy rain/snow"],
        "season_name": ["Winter", "Spring", "Summer", "Fall"],
        "weekday_name": ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"],
        "year": ["2011", "2012"],
    }
    for ax, (feature, label) in zip(axes.ravel(), cat_specs):
        sns.boxplot(
            data=df,
            x=feature,
            y="cnt",
            order=orders.get(feature),
            ax=ax,
            color="#74A9CF",
            fliersize=1,
            linewidth=0.9,
        )
        ax.set_title(label)
        ax.set_xlabel("")
        ax.set_ylabel("Rentals" if ax in axes[:, 0] else "")
        ax.tick_params(axis="x", rotation=25)
    fig.suptitle("Demand distribution by categorical variables", y=1.02, fontsize=17)
    paths["categorical"] = save_fig(fig, "03_categorical_boxplots.png")

    hourly = df.groupby("hr", as_index=False)["cnt"].mean()
    fig, ax = plt.subplots(figsize=(11.2, 4.8))
    sns.lineplot(data=hourly, x="hr", y="cnt", marker="o", color="#1F77B4", ax=ax)
    ax.fill_between(hourly["hr"], hourly["cnt"], color="#1F77B4", alpha=0.12)
    ax.set_title("Average rentals by hour")
    ax.set_xlabel("Hour of day")
    ax.set_ylabel("Average rentals")
    ax.set_xticks(range(0, 24, 1))
    for peak in [8, 17, 18]:
        peak_value = hourly.loc[hourly["hr"] == peak, "cnt"].iloc[0]
        ax.annotate(
            f"{peak}h",
            xy=(peak, peak_value),
            xytext=(peak, peak_value + 45),
            ha="center",
            arrowprops={"arrowstyle": "->", "color": "#B23A48", "lw": 1.2},
            color="#B23A48",
            fontsize=10,
        )
    paths["hourly"] = save_fig(fig, "04_hourly_pattern.png")

    monthly = df.assign(month=df["dteday"].dt.month).groupby(
        ["year", "month"], as_index=False
    )["cnt"].sum()
    fig, ax = plt.subplots(figsize=(11.2, 4.8))
    sns.lineplot(data=monthly, x="month", y="cnt", hue="year", marker="o", ax=ax)
    ax.set_title("Monthly demand evolution: 2011 vs 2012")
    ax.set_xlabel("Month")
    ax.set_ylabel("Total rentals")
    ax.set_xticks(range(1, 13))
    ax.legend(title="Year", frameon=False)
    paths["monthly"] = save_fig(fig, "05_monthly_evolution.png")

    weather = df.groupby("weather_name", as_index=False)["cnt"].mean()
    weather["weather_name"] = pd.Categorical(
        weather["weather_name"],
        categories=["Clear", "Mist / Cloudy", "Light rain/snow", "Heavy rain/snow"],
        ordered=True,
    )
    weather = weather.sort_values("weather_name")
    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    sns.barplot(data=weather, x="cnt", y="weather_name", color="#5B8E7D", ax=ax)
    ax.set_title("Average rentals by weather condition")
    ax.set_xlabel("Average rentals")
    ax.set_ylabel("")
    for container in ax.containers:
        ax.bar_label(container, fmt="%.0f", padding=4)
    paths["weather"] = save_fig(fig, "06_weather_impact.png")

    importances = pd.Series(model.feature_importances_, index=X_train.columns).sort_values()
    fig, ax = plt.subplots(figsize=(9.5, 5.4))
    importances.plot(kind="barh", ax=ax, color="#376996")
    ax.set_title("XGBoost feature importance")
    ax.set_xlabel("Importance score")
    ax.set_ylabel("")
    paths["importance"] = save_fig(fig, "07_feature_importance.png")

    fig, axes = plt.subplots(1, 2, figsize=(12.2, 5))
    sns.regplot(
        x=pred,
        y=y_test.values,
        ax=axes[0],
        scatter_kws={"alpha": 0.24, "s": 14, "color": "#2F6B8F"},
        line_kws={"color": "#B23A48", "linewidth": 2},
    )
    axes[0].plot([0, y_test.max()], [0, y_test.max()], "--", color="#262626", lw=1)
    axes[0].set_title("Predicted vs actual")
    axes[0].set_xlabel("Predicted rentals")
    axes[0].set_ylabel("Actual rentals")

    errors = pred - y_test.values
    axes[1].hist(errors, bins=55, color="#376996", edgecolor="white")
    axes[1].axvline(0, color="#B23A48", linestyle="--", linewidth=2)
    axes[1].set_title("Error distribution")
    axes[1].set_xlabel("Prediction error")
    axes[1].set_ylabel("Frequency")
    fig.suptitle("XGBoost model performance diagnostics", y=1.03, fontsize=17)
    paths["performance"] = save_fig(fig, "08_model_performance.png")

    return paths


def main():
    df = load_data()
    model, X_train, X_test, y_test, pred = train_model(df)
    paths = make_charts(df, model, X_train, y_test, pred)

    total = int(df["cnt"].sum())
    registered = int(df["registered"].sum())
    casual = int(df["casual"].sum())
    by_year = df.groupby("year")["cnt"].sum().to_dict()
    metrics = {
        "rows": int(len(df)),
        "start_date": df["dteday"].min().strftime("%Y-%m-%d"),
        "end_date": df["dteday"].max().strftime("%Y-%m-%d"),
        "total_rentals": total,
        "registered_share": registered / total,
        "casual_share": casual / total,
        "rentals_2011": int(by_year["2011"]),
        "rentals_2012": int(by_year["2012"]),
        "growth_2012": (by_year["2012"] - by_year["2011"]) / by_year["2011"],
        "mae": float(mean_absolute_error(y_test, pred)),
        "r2": float(r2_score(y_test, pred)),
        "peak_hour": int(df.groupby("hr")["cnt"].mean().idxmax()),
        "peak_hour_avg": float(df.groupby("hr")["cnt"].mean().max()),
        "best_weather": str(df.groupby("weather_name")["cnt"].mean().idxmax()),
        "paths": paths,
    }
    (MEDIA_DIR / "metrics.json").write_text(json.dumps(metrics, indent=2), encoding="utf-8")
    print(json.dumps(metrics, indent=2))


if __name__ == "__main__":
    main()

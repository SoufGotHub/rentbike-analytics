#!/usr/bin/env python
# coding: utf-8

# ============================================================
# In[1] — Imports & Chargement des données
# ============================================================

import pandas as pd
import numpy as np
import seaborn as sns
import matplotlib.pyplot as plt

# Scikit-learn — remplace tout le math manuel
from sklearn.linear_model import LinearRegression, Ridge
from xgboost import XGBRegressor
from sklearn.model_selection import train_test_split, cross_val_score
from sklearn.metrics import mean_absolute_error, r2_score
from sklearn.preprocessing import StandardScaler

plt.style.use("ggplot")
sns.set(style="ticks")

# Chargement
data = pd.read_csv("hour.csv")

# Feature engineering : numéro de semaine
data['Week_Number'] = pd.to_datetime(data['dteday']).dt.isocalendar().week.astype(int)

# Suppression des colonnes non nécessaires dès le départ.
# casual et registered sont exclus pour éviter le data leakage:
# cnt = casual + registered.
data = data.drop(['dteday', 'instant', 'casual', 'registered', 'atemp', 'season', 'Week_Number'], axis=1)

data.head()


# ============================================================
# In[2] — Matrice de corrélation 
# ============================================================
# AVANT : calcul manuel avec X.T @ X, division par n, normalisation...
# APRÈS : une seule ligne avec pandas + seaborn

f, ax = plt.subplots(figsize=(14, 10))
sns.heatmap(
    data.corr(),          # pandas calcule Pearson automatiquement
    annot=True,
    fmt=".2f",
    cmap="coolwarm",
    vmin=-1, vmax=1,
    linewidths=0.5,
    ax=ax
)
plt.title("Matrice de corrélation")
plt.tight_layout()
plt.show()


# ============================================================
# In[3] — Visualisation : variables continues vs cnt
# ============================================================

continuous_features = ['temp', 'hum', 'windspeed']

fig, axes = plt.subplots(1, 3, figsize=(18, 5))
for ax, feature in zip(axes, continuous_features):
    sns.regplot(data=data, x=feature, y='cnt', ax=ax, color='steelblue', scatter_kws={'alpha': 0.3})
    ax.set_title(f"{feature} vs cnt")
plt.suptitle("Variables continues vs Nombre de locations", fontsize=14)
plt.tight_layout()
plt.show()


# ============================================================
# In[4] 
# ============================================================

categorical_features = ['weathersit', 'hr', 'mnth', 'weekday', 'holiday', 'workingday', 'yr']

fig, axes = plt.subplots(2, 4, figsize=(22, 10))
axes = axes.flatten()

for i, feature in enumerate(categorical_features):
    sns.boxplot(data=data, x=feature, y='cnt', ax=axes[i], palette='Set2')
    axes[i].set_title(f"{feature} vs cnt")

# Masquer le dernier subplot vide
axes[-1].set_visible(False)

plt.suptitle("Variables catégorielles vs Nombre de locations", fontsize=14)
plt.tight_layout()
plt.show()


# ============================================================
# In[5] — Préparation des données pour la modélisation
# ============================================================

X = data.drop('cnt', axis=1)
y = data['cnt']


X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=0.2, random_state=42
)

print(f"Train : {X_train.shape[0]} lignes | Test : {X_test.shape[0]} lignes")


# ============================================================
# In[6] 
# ============================================================
# APRÈS
xgb_model = XGBRegressor(
    n_estimators  = 500,   # nombre d'arbres
    learning_rate = 0.05,  # vitesse d'apprentissage
    max_depth     = 6,     # profondeur de chaque arbre
    random_state  = 42,
    verbosity     = 0      # pas de logs inutiles
)
xgb_model.fit(X_train, y_train)
y_pred_xgb = xgb_model.predict(X_test)

mae_xgb = mean_absolute_error(y_test, y_pred_xgb)
r2_xgb  = r2_score(y_test, y_pred_xgb)

print("=== XGBoost ===")
print(f"  MAE : {mae_xgb:.2f}")
print(f"  R²  : {r2_xgb:.4f}")

import joblib
joblib.dump(xgb_model, 'bike_model.pkl')
print("Modèle sauvegardé ✅")
# ============================================================
# In[7] 
# ============================================================
importances = pd.Series(
    xgb_model.feature_importances_,
    index=X_train.columns
).sort_values(ascending=True)

fig, ax = plt.subplots(figsize=(10, 6))
importances.plot(kind='barh', ax=ax, color='steelblue')
ax.set_title("Importance des features — XGBoost")
ax.set_xlabel("Score d'importance")
plt.tight_layout()
plt.show()
# ============================================================
# In[8] 
# ============================================================

fig, axes = plt.subplots(1, 2, figsize=(16, 6))

# --- Graphe 1 : Scatter Prédictions vs Réalité ---
sns.regplot(x=y_pred_xgb, y=y_test.values, ax=axes[0],
            color='steelblue', scatter_kws={'alpha': 0.3})
axes[0].plot([0, y_test.max()], [0, y_test.max()], 'r--', label='Prédiction parfaite')
axes[0].set_xlabel("Valeurs prédites")
axes[0].set_ylabel("Valeurs réelles")
axes[0].set_title("XGBoost — Prédictions vs Réalité")
axes[0].legend()

# --- Graphe 2 : Distribution des erreurs ---
errors = y_pred_xgb - y_test.values
axes[1].hist(errors, bins=50, color='steelblue', edgecolor='white')
axes[1].axvline(x=0, color='red', linestyle='--', label='Erreur = 0')
axes[1].set_xlabel("Erreur (prédit - réel)")
axes[1].set_ylabel("Fréquence")
axes[1].set_title("Distribution des erreurs — XGBoost")
axes[1].legend()

plt.suptitle("Performance du modèle XGBoost", fontsize=14)
plt.tight_layout()
plt.show()


# ============================================================
# In[9] — Résumé comparatif final
# ============================================================

summary = pd.DataFrame({
    'Modèle' : ['XGBoost'],
    'MAE'    : [round(mae_xgb, 2)],
    'R²'     : [round(r2_xgb, 4)],
})

print("\n========== RÉSUMÉ FINAL ==========")
print(summary.to_string(index=False))
print("""
Conclusion :
- XGBoost capture les relations non-linéaires (pics matin/soir, saisonnalité).
- casual et registered sont exclus des features pour éviter le data leakage.
- Les métriques sont donc plus réalistes pour une prédiction opérationnelle.
""")
#
# 
# # ============================================================
# In[10] — Prédiction pour un jour/heure donné 
# ============================================================
import joblib
import pandas as pd

model_path = 'bike_model.pkl'
model = joblib.load(model_path)

nouvelle_heure = pd.DataFrame([{
    'yr'        : 1,      # 0=2011, 1=2012
    'mnth'      : 6,      # Juin
    'hr'        : 17,     # 17h
    'holiday'   : 0,      # Pas férié
    'weekday'   : 2,      # Mardi
    'workingday': 1,      # Jour ouvré
    'weathersit': 1,      # Ciel dégagé
    'temp'      : 0.6,    # ~25°C  → temp_réelle ÷ 41
    'hum'       : 0.5,    # 50%    → humidité ÷ 100
    'windspeed' : 0.1,    # vent faible → vitesse ÷ 67
}])

prediction = model.predict(nouvelle_heure)
print(f" Vélos estimés loués : {int(prediction[0])}") 


# %%

import pandas as pd
from sklearn.ensemble import RandomForestRegressor
from sklearn.preprocessing import LabelEncoder
import pickle

# read TAB separated file
df = pd.read_csv("ml_data.csv", sep="\t")

# clean column names
df.columns = df.columns.str.strip().str.lower()

print(df.head())

# encode text
le_purpose = LabelEncoder()
le_equipment = LabelEncoder()

df["purpose"] = le_purpose.fit_transform(df["purpose"])
df["equipment"] = le_equipment.fit_transform(df["equipment"])

# train
X = df[["purpose", "land_size", "equipment"]]
y = df["quantity"]

model = RandomForestRegressor()
model.fit(X, y)

# save
pickle.dump(model, open("model.pkl", "wb"))
pickle.dump(le_purpose, open("le_purpose.pkl", "wb"))
pickle.dump(le_equipment, open("le_equipment.pkl", "wb"))

print("Model trained successfully")
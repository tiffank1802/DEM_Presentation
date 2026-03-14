import pandas as pd
import seaborn as sns
df=pd.read_csv("/kaggle/input/competitions/colombian-ai-olympiad-pr-3-five-artists/sample_submission.csv")
print(df.describe())
print(f"{df['image_id']*2}")
"""Reproducible chapter 8 analysis. Run from the lesson8 folder.
Uses local Statlog data; does not overwrite any teaching assets.
"""
from pathlib import Path
import sys, json, hashlib, warnings, platform
LOCAL = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(LOCAL / '.tmp/research/packages'))
import numpy as np
import pandas as pd
import scipy, sklearn
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from sklearn.base import clone
from sklearn.compose import ColumnTransformer
from sklearn.preprocessing import StandardScaler, OneHotEncoder
from sklearn.pipeline import Pipeline, make_pipeline
from sklearn.linear_model import LogisticRegression
from sklearn.discriminant_analysis import LinearDiscriminantAnalysis
from sklearn.naive_bayes import GaussianNB
from sklearn.dummy import DummyClassifier
from sklearn.model_selection import train_test_split, StratifiedKFold, RepeatedStratifiedKFold, cross_val_predict
from sklearn.metrics import roc_auc_score, average_precision_score, brier_score_loss, log_loss, confusion_matrix, roc_curve
from sklearn.calibration import calibration_curve
from sklearn.exceptions import ConvergenceWarning
from sklearn.datasets import load_breast_cancer
from threadpoolctl import threadpool_limits

OUT=Path(__file__).resolve().parent
OUT.mkdir(exist_ok=True,parents=True)
SEED=2026
source=LOCAL/'assets/pbl-linear-models-lda-logistic-regression/statlog-heart.csv'
data=pd.read_csv(source)
target='heart_disease_present'
cont=['age','resting_bp','serum_cholesterol','max_heart_rate','oldpeak']
numeric=cont+['major_vessels']
binary=['sex','fasting_blood_sugar','exercise_angina']
cats=['chest_pain','resting_ecg','st_slope','thal']
levels=[[1,2,3,4],[0,1,2],[1,2,3],[3,6,7]]
X=data.drop(columns=target); y=data[target]
dev,test=train_test_split(np.arange(len(data)),test_size=.2,stratify=y,random_state=SEED)
xd,yd=X.iloc[dev],y.iloc[dev]
xt,yt=X.iloc[test],y.iloc[test]
def pre(num=numeric):
 return ColumnTransformer([('numeric',StandardScaler(),num),('binary','passthrough',binary),('categorical',OneHotEncoder(categories=levels,drop='first',handle_unknown='ignore',sparse_output=False),cats)],verbose_feature_names_out=False)
def lr(): return LogisticRegression(C=np.inf,solver='lbfgs',max_iter=10000,tol=1e-8)
models={'Prevalence':make_pipeline(pre(),DummyClassifier(strategy='prior')),'Gaussian NB':make_pipeline(pre(),GaussianNB()),'LDA':make_pipeline(pre(),LinearDiscriminantAnalysis()),'Logistic':make_pipeline(pre(),lr())}
def metrics(yy,p,t=.5):
 tn,fp,fn,tp=confusion_matrix(yy,np.asarray(p)>=t,labels=[0,1]).ravel()
 return dict(AUC=float(roc_auc_score(yy,p)),AP=float(average_precision_score(yy,p)),Brier=float(brier_score_loss(yy,p)),LogLoss=float(log_loss(yy,p,labels=[0,1])),TN=int(tn),FP=int(fp),FN=int(fn),TP=int(tp),Sensitivity=float(tp/(tp+fn)),Specificity=float(tn/(tn+fp)),Precision=float(tp/(tp+fp)) if tp+fp else 0.,Accuracy=float((tp+tn)/len(yy)),Cost=int(5*fn+fp),Threshold=float(t))
def save(name,rows):
 frame=pd.DataFrame(rows);frame.to_csv(OUT/(name+'.csv'),index=False,encoding='utf-8-sig');return frame

with threadpool_limits(limits=1):
 print('Step 1 audit',flush=True)
 other=pd.read_csv(LOCAL/'data/heart.csv')
 audit=dict(shape=list(data.shape),source_sha256=hashlib.sha256(source.read_bytes()).hexdigest(),missing=int(data.isna().sum().sum()),duplicate_rows=int(data.duplicated().sum()),duplicate_features=int(X.duplicated().sum()),classes=y.value_counts().sort_index().to_dict(),other_missing=int(other.isna().sum().sum()),other_incomplete_rows=int(other.isna().any(axis=1).sum()),other_chol_zeros=int(other.chol.eq(0).sum()),other_missing_by_column=other.isna().sum().to_dict(),splits={k:dict(n=len(ix),positive=int(y.iloc[ix].sum())) for k,ix in [('development',dev),('historical_holdout',test)]})
 save('split_records',[dict(row=int(i)+1,split='development' if i in dev else 'historical_holdout',target=int(y.iloc[i])) for i in range(len(data))])
 describe=[]
 for c in X:
  describe.append(dict(feature=c,minimum=float(X[c].min()),maximum=float(X[c].max()),n_unique=int(X[c].nunique()),mean=float(X[c].mean()),absence_mean=float(X.loc[y==0,c].mean()),presence_mean=float(X.loc[y==1,c].mean())))
 save('descriptive',describe)
 print('Step 2 repeated CV',flush=True)
 cv=RepeatedStratifiedKFold(n_splits=5,n_repeats=5,random_state=SEED)
 folds=list(cv.split(xd,yd)); cvrows=[]
 for name,m in models.items():
  for j,(a,b) in enumerate(folds):
   fit=clone(m).fit(xd.iloc[a],yd.iloc[a]);p=fit.predict_proba(xd.iloc[b])[:,1]
   cvrows.append(dict(Model=name,Fold=j+1,**metrics(yd.iloc[b],p)))
  print(name,'CV done',flush=True)
 cvtable=save('repeated_cv',cvrows)
 summary=cvtable.groupby('Model')[['AUC','AP','Brier','LogLoss','Sensitivity','Specificity','Cost']].agg(['mean','std'])
 summary.columns=['_'.join(c) for c in summary.columns];summary.reset_index().to_csv(OUT/'cv_summary.csv',index=False,encoding='utf-8-sig')
 oof={};thresholds={};threshold_rows=[];oof_rows=[]
 cv5=StratifiedKFold(5,shuffle=True,random_state=SEED)
 for name,m in models.items():
  p=cross_val_predict(m,xd,yd,cv=cv5,method='predict_proba')[:,1];oof[name]=p
  if name in ['Logistic','LDA']:
   rr=[dict(Model=name,**metrics(yd,p,t)) for t in np.round(np.linspace(.05,.95,181),3)]
   threshold_rows.extend(rr)
   best=sorted(rr,key=lambda d:(d['Cost'],-d['Sensitivity'],-d['Specificity'],d['Threshold']))[0]
   thresholds[name]=best['Threshold']
  else: thresholds[name]=.5
  oof_rows.append(dict(Model=name,**metrics(yd,p,thresholds[name])))
 th=save('threshold_audit',threshold_rows);oof_table=save('oof_selected',oof_rows)
 # Transparent retrospective development rule, not a prospective preregistration.
 primary=sorted([r for r in oof_rows if r['Model'] in ['LDA','Logistic']],key=lambda r:(r['Cost'],r['Brier'],r['Model']))[0]['Model']
 protocol=dict(primary=primary,thresholds=thresholds,choice_rule='development OOF cost first, Brier tie-break',cost='5FN+FP',holdout_status='historical teaching holdout previously inspected; not untouched external validation',n_folds=5,n_repeats=5,seed=SEED)
 (OUT/'frozen_protocol.json').write_text(json.dumps(protocol,indent=2,ensure_ascii=False),encoding='utf-8')
 print('Step 3 assumptions and coefficients',flush=True)
 z=pd.DataFrame(StandardScaler().fit_transform(xd[numeric]),index=xd.index,columns=numeric)
 cov0=z.loc[yd==0].cov().values;cov1=z.loc[yd==1].cov().values
 covdiff=np.linalg.norm(cov1-cov0,'fro')/((np.linalg.norm(cov0,'fro')+np.linalg.norm(cov1,'fro'))/2)
 assume=[]
 for c in numeric:
  assume.append(dict(feature=c,skew_absence=float(xd.loc[yd==0,c].skew()),skew_presence=float(xd.loc[yd==1,c].skew())))
 save('assumptions',assume)
 fitted={n:clone(m).fit(xd,yd) for n,m in models.items()}
 log=fitted['Logistic']; names=log[0].get_feature_names_out();beta=log[1].coef_[0];refscale=log[0].named_transformers_['numeric'].scale_
 boot=[];fails=0;convergence_warnings=0
 rng=np.random.default_rng(SEED)
 for b in range(300):
  idx=rng.integers(0,len(xd),len(xd))
  try:
   with warnings.catch_warnings(record=True) as caught:
    warnings.simplefilter('always',ConvergenceWarning)
    f=clone(models['Logistic']).fit(xd.iloc[idx],yd.iloc[idx])
   convergence_warnings+=sum(issubclass(w.category,ConvergenceWarning) for w in caught)
   bb=f[1].coef_[0].copy()
   bb[:len(numeric)]*=refscale/f[0].named_transformers_['numeric'].scale_
   boot.append(bb)
  except Exception: fails+=1
 boots=np.asarray(boot)
 coeff=[]
 for j,c in enumerate(names):
  lo,hi=np.quantile(boots[:,j],[.025,.975])
  coeff.append(dict(feature=c,beta=float(beta[j]),OR=float(np.exp(beta[j])),beta_ci_low=float(lo),beta_ci_high=float(hi),OR_ci_low=float(np.exp(np.clip(lo,-700,700))),OR_ci_high=float(np.exp(np.clip(hi,-700,700))),sign_stability=float(np.mean(np.sign(boots[:,j])==np.sign(beta[j])))))
 save('coefficients',coeff);np.save(OUT/'coefficient_bootstrap.npy',boots)
 # Age near-duplicate experiment, development data and OOF only.
 stress=xd.copy();stress['age_near_duplicate']=stress.age+rng.normal(0,.25,len(xd))
 stressm=make_pipeline(pre(numeric+['age_near_duplicate']),lr())
 sf=clone(stressm).fit(stress,yd)
 snames=sf[0].get_feature_names_out();sc=pd.Series(sf[1].coef_[0],index=snames)
 sp=cross_val_predict(stressm,stress,yd,cv=cv5,method='predict_proba')[:,1]
 stress_result=dict(age_corr=float(stress[['age','age_near_duplicate']].corr().iloc[0,1]),original_age=float(beta[list(names).index('age')]),stress_age=float(sc.age),stress_duplicate=float(sc.age_near_duplicate),original_oof_auc=float(roc_auc_score(yd,oof['Logistic'])),stress_oof_auc=float(roc_auc_score(yd,sp)))
 # Fixed physical-unit perturbation check.
 unit=xd.copy();unit.age=unit.age/10
 uf=clone(models['Logistic']).fit(unit,yd)
 unit_diff=float(np.max(np.abs(uf.predict_proba(unit)[:,1]-log.predict_proba(xd)[:,1])))
 # Predefined 5-variable vs 13-variable comparison on training/validation.
 train,val=train_test_split(dev,test_size=.25,stratify=y.iloc[dev],random_state=SEED)
 selection=[]
 for name,est in [('Logistic',lr()),('LDA',LinearDiscriminantAnalysis())]:
  for size in [5,13]:
   m=make_pipeline(StandardScaler(),clone(est)) if size==5 else make_pipeline(pre(),clone(est))
   cols=cont if size==5 else list(X)
   m.fit(X.iloc[train][cols],y.iloc[train]);p=m.predict_proba(X.iloc[val][cols])[:,1]
   for t in [.5,.2]: selection.append(dict(Model=name,Inputs=size,**metrics(y.iloc[val],p,t)))
 save('input_selection_validation',selection)
 # A single predefined monotonic-transform sensitivity analysis; all within development.
 xtrans=xd.copy();xtrans.serum_cholesterol=np.log(xtrans.serum_cholesterol);xtrans.oldpeak=np.log1p(xtrans.oldpeak)
 transrows=[]
 for name in ['LDA','Logistic']:
  pp=cross_val_predict(models[name],xtrans,yd,cv=cv5,method='predict_proba')[:,1]
  transrows.append(dict(Model=name,Transform='log(chol),log1p(oldpeak)',**metrics(yd,pp,.5)))
 save('transform_sensitivity',transrows)
 print('Step 4 historical holdout',flush=True)
 probs={n:m.predict_proba(xt)[:,1] for n,m in fitted.items()}
 testrows=[]
 for n,p in probs.items():
  for t in sorted(set([.5,thresholds[n]])):testrows.append(dict(Model=n,**metrics(yt,p,t)))
 save('historical_holdout',testrows)
 # Paired stratified bootstrap of fixed predictions, not refitting.
 bootrows=[];rng=np.random.default_rng(SEED);ya=yt.to_numpy();ix0=np.flatnonzero(ya==0);ix1=np.flatnonzero(ya==1)
 paired=[]
 for b in range(2000):
  ix=np.r_[rng.choice(ix0,len(ix0),replace=True),rng.choice(ix1,len(ix1),replace=True)]
  mm={n:metrics(ya[ix],probs[n][ix],thresholds[n]) for n in ['LDA','Logistic']}
  for n,m in mm.items():
   for k in ['AUC','AP','Brier','Sensitivity','Specificity','Cost']:bootrows.append(dict(Model=n,Metric=k,Value=m[k]))
  paired.append(dict(AUC=mm['LDA']['AUC']-mm['Logistic']['AUC'],Brier=mm['LDA']['Brier']-mm['Logistic']['Brier'],Cost=mm['LDA']['Cost']-mm['Logistic']['Cost']))
 bt=pd.DataFrame(bootrows);cis=[]
 for (n,k),g in bt.groupby(['Model','Metric']):
  lo,hi=g.Value.quantile([.025,.975]);point=metrics(yt,probs[n],thresholds[n])[k]
  cis.append(dict(Model=n,Metric=k,Estimate=point,Low=float(lo),High=float(hi)))
 save('holdout_intervals',cis)
 diffs={k:dict(estimate=metrics(yt,probs['LDA'],thresholds['LDA'])[k]-metrics(yt,probs['Logistic'],thresholds['Logistic'])[k],low=float(pd.DataFrame(paired)[k].quantile(.025)),high=float(pd.DataFrame(paired)[k].quantile(.975))) for k in ['AUC','Brier','Cost']}
 # Migration exercise: built-in data, development OOF only; no extra test claims.
 breast=load_breast_cancer(as_frame=True);bx=breast.data;by=(breast.target==0).astype(int)
 bi,_=train_test_split(np.arange(len(bx)),test_size=.2,stratify=by,random_state=SEED)
 transfer=[]
 for n,m in [('LDA',LinearDiscriminantAnalysis()),('Logistic',LogisticRegression(C=1.,max_iter=10000))]:
  pp=cross_val_predict(make_pipeline(StandardScaler(),m),bx.iloc[bi],by.iloc[bi],cv=cv5,method='predict_proba')[:,1]
  transfer.append(dict(Model=n,**metrics(by.iloc[bi],pp,.5)))
 save('breast_transfer_oof',transfer)
 # Scientific plots.
 plt.rcParams.update({'font.sans-serif':['Microsoft YaHei','SimHei','DejaVu Sans'],'axes.unicode_minus':False,'font.size':10,'axes.spines.top':False,'axes.spines.right':False})
 colors={'LDA':'#ad542c','Logistic':'#22678a','Gaussian NB':'#698a42','Prevalence':'#777777'}
 fig,ax=plt.subplots(1,2,figsize=(10.7,3.8),layout='constrained')
 order=['Prevalence','Gaussian NB','LDA','Logistic'];ax[0].boxplot([cvtable.loc[cvtable.Model==n,'AUC'] for n in order],tick_labels=['比例基线','Gaussian NB','LDA','逻辑回归'],widths=.5)
 ax[0].set(ylabel='ROC-AUC',title='A  开发集重复五折验证',ylim=(.45,1.02))
 for n in ['LDA','Logistic']:
  tt=th[th.Model==n];ax[1].plot(tt.Threshold,tt.Cost,label=n,color=colors[n]);ax[1].axvline(thresholds[n],color=colors[n],ls='--',alpha=.6)
 ax[1].set(xlabel='概率阈值',ylabel='5 × FN + FP',title='B  开发集折外预测的错误代价');ax[1].legend()
 fig.savefig(OUT/'figure1_development.png',dpi=220);plt.close(fig)
 fig,ax=plt.subplots(1,2,figsize=(10.7,3.8),layout='constrained')
 for n in ['LDA','Logistic']:
  fpr,tpr,_=roc_curve(yt,probs[n]);ax[0].plot(fpr,tpr,color=colors[n],label=f'{n}  AUC={roc_auc_score(yt,probs[n]):.3f}')
  obs,pred=calibration_curve(yt,probs[n],n_bins=5,strategy='quantile');ax[1].plot(pred,obs,'o-',color=colors[n],label=n)
 for a in ax:a.plot([0,1],[0,1],ls='--',color='gray',lw=.8);a.legend()
 ax[0].set(xlabel='假阳性率',ylabel='敏感度',title='A  历史教学留出集 ROC')
 ax[1].set(xlabel='平均预测概率',ylabel='观察阳性比例',title='B  五组分位数校准曲线')
 fig.savefig(OUT/'figure2_holdout.png',dpi=220);plt.close(fig)
 fig,ax=plt.subplots(1,2,figsize=(10.7,3.9),layout='constrained')
 cc=pd.DataFrame(coeff).set_index('feature').loc[cont];labels=['年龄','静息血压','胆固醇','最大心率','ST 段压低']
 ax[0].errorbar(cc.beta,np.arange(5),xerr=np.vstack([cc.beta-cc.beta_ci_low,cc.beta_ci_high-cc.beta]),fmt='o',capsize=3,color='#22678a');ax[0].set_yticks(range(5),labels);ax[0].axvline(0,color='gray',lw=.8)
 ax[0].set(xlabel='每增加固定开发集 1 SD 的系数',title='A  300 次 bootstrap 百分位区间')
 ax[1].bar(['原年龄系数','加入重复后的年龄','近重复年龄'],[stress_result['original_age'],stress_result['stress_age'],stress_result['stress_duplicate']],color=['#22678a','#ad542c','#698a42']);ax[1].axhline(0,color='gray',lw=.8);ax[1].tick_params(axis='x',labelsize=9);ax[1].set(ylabel='标准化系数',title='B  近重复变量使权重重新分配')
 fig.savefig(OUT/'figure3_coefficients.png',dpi=220);plt.close(fig)
 result=dict(audit=audit,protocol=protocol,cv=summary.reset_index().to_dict('records'),oof=oof_rows,test=testrows,ci=cis,paired_differences=diffs,coefficients=coeff,stress=stress_result,covariance_difference=float(covdiff),unit_probability_difference=unit_diff,bootstrap_success=len(boot),bootstrap_failures=fails,bootstrap_convergence_warnings=convergence_warnings,input_selection=selection,transforms=transrows,transfer=transfer,software=dict(python=platform.python_version(),sklearn=sklearn.__version__,numpy=np.__version__,pandas=pd.__version__,scipy=scipy.__version__))
 (OUT/'results.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
 print(json.dumps({k:result[k] for k in ['protocol','oof','test','stress','paired_differences','bootstrap_success','bootstrap_failures','bootstrap_convergence_warnings','software']},ensure_ascii=False,indent=2),flush=True)

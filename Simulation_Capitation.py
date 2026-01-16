import csv
import os
import numpy as np
import pymysql
import pandas as pd
import cryptography
from openpyxl.workbook import Workbook

def main():
    Dir_student = '/home/simadm1/MinorSim/healthcare/data'
    static_dir = '/home/simadm1/MinorSim/healthcare/results'
    # print(Dir_student)
    # workingDir=r"D:\Dropbox\BoxOld\FEDSshare\healthcare\SimuWebV2\MinorSim\MinorSim\results"
    connection = pymysql.connect(host='208.118.251.109',
                    user='root1',
                    password='{n68H,XM',
                    database='minorsimv3',
                    )
    with connection:
        with connection.cursor() as cursor:
            # Read a single record
            sql = "SELECT * FROM minorsimv3.healthcare_question1;"
            cursor.execute(sql)
            rows = cursor.fetchall()
            fp_1 = open(Dir_student+"/provider.csv",  'w')
            # myFile = csv.writer(fp)
            myFile = csv.writer(fp_1,delimiter='|')
            myFile.writerows(rows)

            sql = "SELECT * FROM minorsimv3.healthcare_question2;"
            cursor.execute(sql)
            rows = cursor.fetchall()
            fp_2 = open(Dir_student+"/employee.csv",  'w')
            # myFile = csv.writer(fp)
            myFile = csv.writer(fp_2,delimiter='|')
            myFile.writerows(rows)


            sql = "SELECT * FROM minorsimv3.healthcare_question3;"
            cursor.execute(sql)
            rows = cursor.fetchall()
            fp_3 = open(Dir_student+"/payerMix.csv",  'w')
            # myFile = csv.writer(fp)
            myFile = csv.writer(fp_3,delimiter='|')
            myFile.writerows(rows)

            sql = "SELECT * FROM minorsimv3.healthcare_question4;"
            cursor.execute(sql)
            rows = cursor.fetchall()
            fp_4 = open(Dir_student+"/otherRevenue.csv",  'w')
            # myFile = csv.writer(fp)
            myFile = csv.writer(fp_4,delimiter='|')
            myFile.writerows(rows)


            sql_visit = "SELECT * FROM minorsimv3.healthcare_question_visit;"
            cursor.execute(sql_visit)
            rows = cursor.fetchall()
            fp_visit = open(Dir_student+"/visits.csv",'w')
            myFile = csv.writer(fp_visit,delimiter='|')
            myFile.writerows(rows)

            game_period = "SELECT * FROM minorsimv3.healthcare_period;"
            cursor.execute(game_period)
            rows = cursor.fetchall()
            fp_period = open(Dir_student + "/period.csv", 'w')
            # myFile = csv.writer(fp)
            myFile = csv.writer(fp_period, delimiter='|')
            myFile.writerows(rows)

            sql = "SELECT * FROM minorsimv3.healthcare_questionaddon;"
            cursor.execute(sql)
            rows = cursor.fetchall()
            fp_addon = open(Dir_student+"/addon.csv",  'w')
            # myFile = csv.writer(fp)
            myFile = csv.writer(fp_addon,delimiter='|')
            myFile.writerows(rows)

            fp_1.close()
            fp_visit.close()
            fp_2.close()
            fp_3.close()
            fp_4.close()
            fp_period.close()
            fp_addon.close()
    # define parameters:
    # overhead_parm = 0.6
    collection_pam_eff = 0.8
    collection_pam_low = 0.75
    collection_pam_over = 0.7
    # 0.8
    # too many:
    # below 3.5: 75%
    # ratio: 4.25; collection: 70%
    insurance_rate = 1400
    billing_cost = 0.07
    AllProdNum = 30

    # CAPITATION PARAMETERS
    panel_size = 2500  # patients per provider
    pmpm_adult = 20    # per member per month for adult providers
    pmpm_pediatric = 15  # per member per month for pediatric providers
    num_months = 3     # number of months in the period

    # get period:
    df_period = pd.read_csv(Dir_student + "/period.csv",sep='|',header=None)
    df_period.columns = ['ID','Period','Deadline']
    game_period = df_period['Period'].iloc[0]

    # -----------------------------calculate costs:----------------------------
    # provider:
    df_provider=pd.read_csv(Dir_student+"/provider.csv",sep='|',header=None)
    df_provider.columns = ['ID','Period','is-active','created_time','index','Provider','Compensation','Current_number','New_number','user_id']
    # df_provider.to_csv(Dir_student+"/test_Prod0.csv",sep="|",index=False)

    # df_provider = df_provider[df_provider["user_id"]>0]
    # df_provider = df_provider[df_provider['Period']==game_period]
    df_provider['user_group'] = df_provider.groupby(['user_id']).ngroup()
    df_provider.loc[df_provider["user_id"].isnull(),'New_number']=df_provider["Current_number"]
    df_provider.loc[(df_provider["user_id"].notnull()) & (df_provider["New_number"].isnull()) ,'New_number']=0

    # 1st month:
    df_provider_mo1 = df_provider
    df_provider_mo1["month"] = 1
    # fire:
    df_provider_mo1.loc[df_provider_mo1["New_number"] < df_provider_mo1["Current_number"],'cost_prod_num_mo'] = 0.5*df_provider_mo1["New_number"] +0.5*df_provider_mo1["Current_number"]
    # new hire: or the same
    df_provider_mo1.loc[df_provider_mo1["New_number"] >= df_provider_mo1["Current_number"],'cost_prod_num_mo'] = df_provider_mo1["New_number"]
    # calculate service:
    df_provider_mo1.loc[df_provider_mo1["New_number"] < df_provider_mo1["Current_number"],'service_prod_num_mo'] = 0.5*df_provider_mo1["New_number"] +0.5*df_provider_mo1["Current_number"]
    df_provider_mo1.loc[df_provider_mo1["New_number"] >= df_provider_mo1["Current_number"],'service_prod_num_mo'] =  df_provider_mo1["Current_number"]

    # 2nd month:
    df_provider_mo2 = df_provider.copy()
    df_provider_mo2["month"] = 2

    df_provider_mo2.loc[df_provider_mo2["New_number"] < df_provider_mo2["Current_number"],'cost_prod_num_mo'] = df_provider_mo2["New_number"]
    df_provider_mo2.loc[df_provider_mo2["New_number"] >= df_provider_mo2["Current_number"],'cost_prod_num_mo'] = df_provider_mo2["New_number"]
    # calculate service:
    df_provider_mo2.loc[df_provider_mo2["New_number"] < df_provider_mo2["Current_number"],'service_prod_num_mo'] = df_provider_mo2["New_number"]
    df_provider_mo2.loc[df_provider_mo2["New_number"] >= df_provider_mo2["Current_number"],'service_prod_num_mo'] = df_provider_mo2["New_number"]

    # 3rd month:
    df_provider_mo3 = df_provider.copy()
    df_provider_mo3["month"] = 3

    df_provider_mo3.loc[df_provider_mo3["New_number"] < df_provider_mo3["Current_number"],'cost_prod_num_mo'] = df_provider_mo3["New_number"]
    df_provider_mo3.loc[df_provider_mo3["New_number"] >= df_provider_mo3["Current_number"],'cost_prod_num_mo'] = df_provider_mo3["New_number"]
    # calculate service:
    df_provider_mo3.loc[df_provider_mo3["New_number"] < df_provider_mo3["Current_number"],'service_prod_num_mo'] = df_provider_mo3["New_number"]
    df_provider_mo3.loc[df_provider_mo3["New_number"] > df_provider_mo3["Current_number"],'service_prod_num_mo'] =  df_provider_mo3["New_number"]
    df_provider_mo3.loc[df_provider_mo3["New_number"] == df_provider_mo3["Current_number"],'service_prod_num_mo'] = df_provider_mo3["Current_number"]

    # 4th month:
    df_provider_mo4 = df_provider_mo3.copy()
    df_provider_mo4["month"] = 4

    # 5th month:
    df_provider_mo5 = df_provider.copy()
    df_provider_mo5["month"] = 5

    df_provider_mo5.loc[df_provider_mo5["New_number"] < df_provider_mo5["Current_number"],'cost_prod_num_mo'] = df_provider_mo5["New_number"]
    df_provider_mo5.loc[df_provider_mo5["New_number"] >= df_provider_mo5["Current_number"],'cost_prod_num_mo'] = df_provider_mo5["New_number"]
    # calculate service:
    df_provider_mo5.loc[df_provider_mo5["New_number"] < df_provider_mo5["Current_number"],'service_prod_num_mo'] = df_provider_mo5["New_number"]
    df_provider_mo5.loc[df_provider_mo5["New_number"] >= df_provider_mo5["Current_number"],'service_prod_num_mo'] = df_provider_mo5["New_number"]

    # 6th month:
    df_provider_mo6 =df_provider_mo5.copy()
    df_provider_mo6["month"] = 6

    if game_period==1:

        df_provider_mons = pd.concat([df_provider_mo1,df_provider_mo2,df_provider_mo3],axis=0, ignore_index = True)
    else:

        df_provider_mons = pd.concat([df_provider_mo1,df_provider_mo2,df_provider_mo3],axis=0, ignore_index = True)
    df_provider_mons = df_provider_mons.drop(["is-active"],axis=1).copy()
    df_provider_mons["cost_Malpractice_insurance_mo"] = df_provider_mons["cost_prod_num_mo"] * insurance_rate
    df_provider_mons["cost_prod_salary_mo"] = df_provider_mons["cost_prod_num_mo"] * df_provider_mons["Compensation"]/12
    df_provider_mons["tot_service_hours_mo"] = df_provider_mons["service_prod_num_mo"] *8*22
    # df_provider_mons.to_csv(Dir_student+"/test_ProdM.csv",sep="|",index=False)
    df_provider_mons.loc[df_provider_mons["user_id"].isnull(),'user_id'] = -999

    df_provider_period = pd.pivot_table(df_provider_mons,index=["user_id","Period"],values=["cost_Malpractice_insurance_mo","cost_prod_salary_mo","service_prod_num_mo","New_number","Current_number"] ,aggfunc=np.sum).reset_index()
    df_max_pd = pd.pivot_table(df_provider_period,index=['user_id'],values=['New_number'] ,aggfunc=np.max).reset_index()
    # df_provider_period.to_csv(Dir_student+"/test_ProdM2.csv",sep="|",index=False)

    df_max_pd2 = df_max_pd.merge(df_provider_period[['user_id','Period','New_number']],on=['user_id','New_number'])
    df_max_pd2.rename(columns={'New_number':'max_prod', 'Period':'Prod_space_pd'},inplace=True)

    df_provider_period=df_provider_period.merge(df_max_pd2,on=['user_id'])

    df_provider_period['Add_space_pd_id'] = df_provider_period['max_prod']-AllProdNum
    df_provider_period['pd_find'] = df_provider_period['Period']- df_provider_period['Prod_space_pd']+1

    df_provider_period['Add_space_pd']=np.where((df_provider_period['Add_space_pd_id']>0) & (df_provider_period['pd_find']>0),df_provider_period['Add_space_pd_id']*845,0)

    df_provider_period.rename(columns={"cost_Malpractice_insurance_mo":"cost_Malpractice_insurance_pd","cost_prod_salary_mo":"cost_prod_salary_pd","service_prod_num_mo":"service_prod_num_pd"},inplace=True)

    # employee:
    df_employee = pd.read_csv(Dir_student+"/employee.csv",sep='|',header=None)
    df_employee.columns = ['ID','Period','is-active','created_time','index','employee' ,'Compensation','Current_number','New_number','user_id']
    # df_employee = df_employee[df_employee["user_id"]>0]
    df_employee = df_employee.drop(["is-active",'created_time','index'],axis=1)
    df_employee['user_group'] = df_employee.groupby(['user_id']).ngroup()
    df_employee.loc[df_employee["user_id"].isnull(),'New_number']=df_employee["Current_number"]
    df_employee.loc[(df_employee["user_id"].notnull()) & (df_employee["New_number"].isnull()) ,'New_number']=0

    # 1st month:
    df_employee_mo1 = df_employee.copy()
    df_employee_mo1["month"] = 1

    # fire:
    df_employee_mo1.loc[df_employee_mo1["New_number"] < df_employee_mo1["Current_number"],'cost_empl_num_mo'] = 0.5*df_employee_mo1["New_number"] +0.5*df_employee_mo1["Current_number"]
    # new hire: or the same
    df_employee_mo1.loc[df_employee_mo1["New_number"] >= df_employee_mo1["Current_number"],'cost_empl_num_mo'] = df_employee_mo1["New_number"]
    # calculate service:
    df_employee_mo1.loc[df_employee_mo1["New_number"] < df_employee_mo1["Current_number"],'service_empl_num_mo'] = 0.5*df_employee_mo1["New_number"] +0.5*df_employee_mo1["Current_number"]
    df_employee_mo1.loc[df_employee_mo1["New_number"] >= df_employee_mo1["Current_number"],'service_empl_num_mo'] =  df_employee_mo1["Current_number"]

    # 2nd month:
    df_employee_mo2 = df_employee.copy()
    df_employee_mo2["month"] = 2

    df_employee_mo2.loc[df_employee_mo2["New_number"] < df_employee_mo2["Current_number"],'cost_empl_num_mo'] = df_employee_mo2["New_number"]
    df_employee_mo2.loc[df_employee_mo2["New_number"] >= df_employee_mo2["Current_number"],'cost_empl_num_mo'] = df_employee_mo2["New_number"]
    df_employee_mo2.loc[df_employee_mo2["New_number"] < df_employee_mo2["Current_number"],'service_empl_num_mo'] = df_employee_mo2["New_number"]
    df_employee_mo2.loc[df_employee_mo2["New_number"] >= df_employee_mo2["Current_number"],'service_empl_num_mo'] = df_employee_mo2["New_number"]

    # 3rd month:
    df_employee_mo3 = df_employee.copy()
    df_employee_mo3["month"] = 3

    df_employee_mo3.loc[df_employee_mo3["New_number"] < df_employee_mo3["Current_number"],'cost_empl_num_mo'] = df_employee_mo3["New_number"]
    df_employee_mo3.loc[df_employee_mo3["New_number"] >= df_employee_mo3["Current_number"],'cost_empl_num_mo'] = df_employee_mo3["New_number"]

    df_employee_mo3.loc[df_employee_mo3["New_number"] < df_employee_mo3["Current_number"],'service_empl_num_mo'] = df_employee_mo3["New_number"]
    df_employee_mo3.loc[df_employee_mo3["New_number"] > df_employee_mo3["Current_number"],'service_empl_num_mo'] = 0.5* df_employee_mo3["New_number"]
    df_employee_mo3.loc[df_employee_mo3["New_number"] == df_employee_mo3["Current_number"],'service_empl_num_mo'] = df_employee_mo3["Current_number"]

    # 4th month:
    df_employee_mo4 = df_employee_mo3.copy()
    df_employee_mo4["month"] = 4

    # 5th month:
    df_employee_mo5 = df_employee.copy()
    df_employee_mo5["month"] = 5
    df_employee_mo5.loc[df_employee_mo5["New_number"] < df_employee_mo5["Current_number"],'cost_empl_num_mo'] = df_employee_mo5["New_number"]
    df_employee_mo5.loc[df_employee_mo5["New_number"] >= df_employee_mo5["Current_number"],'cost_empl_num_mo'] = df_employee_mo5["New_number"]
    df_employee_mo5.loc[df_employee_mo5["New_number"] < df_employee_mo5["Current_number"],'service_empl_num_mo'] = df_employee_mo5["New_number"]
    df_employee_mo5.loc[df_employee_mo5["New_number"] >= df_employee_mo5["Current_number"],'service_empl_num_mo'] = df_employee_mo5["New_number"]

    # 6th month:
    df_employee_mo6 =df_employee_mo5.copy()
    df_employee_mo6["month"] = 6

    if game_period == 1:
        df_employee_mons = pd.concat([df_employee_mo1,df_employee_mo2,df_employee_mo3],axis=0, ignore_index = True)
    else:
        df_employee_mons = pd.concat([df_employee_mo1,df_employee_mo2,df_employee_mo3],axis=0, ignore_index = True)
    # df_employee_period.to_csv(Dir_student+"/test_emPeriod.csv",sep="|",index=False)
    # df_employee_mons["tot_service_empl_num_mo"] = df_employee_mons.groupby(["user_group","Period","month"])["service_empl_num_mo"].transform('sum')
    df_employee_mons["cost_empl_salary_mo"] = df_employee_mons["cost_empl_num_mo"] * df_employee_mons["Compensation"]/12

    # df_prod_empl = pd.merge(df_provider, df_employee_period, on=['Period','user_id','month'])
    df_employee_mons['cost_rent_mo'] = 30645
    df_employee_mons['cost_tel_web_mo'] = 400
    df_employee_mons['cost_EMR_mo'] = 450
    df_employee_mons['cost_off_sply_mo'] = 2200
    df_employee_mons['cost_liab_ins_mo'] = 775

    df_employee_mons['costAllOther_mo'] = df_employee_mons['cost_rent_mo']+df_employee_mons['cost_tel_web_mo']+df_employee_mons['cost_EMR_mo']+df_employee_mons['cost_off_sply_mo']\
                                          +df_employee_mons['cost_liab_ins_mo']
    df_employee_mons.loc[df_employee_mons["user_id"].isnull(),'user_id'] = -999
    df_eml_parm = pd.read_csv(Dir_student+"/staff_parm.csv",sep='|')
    df_empl_rev_adj = pd.merge(df_employee_mons,df_eml_parm, on=['employee'])
    df_empl_rev_adj = df_empl_rev_adj[df_empl_rev_adj['month']==1]
    df_empl_rev_adj["check_staff"] = df_empl_rev_adj["Current_number"] -df_empl_rev_adj["New_number"]
    df_empl_rev_adj.loc[df_empl_rev_adj["check_staff"] >0,"check_staff_adj"]=df_empl_rev_adj["hire_rev_rate"]
    df_empl_rev_adj.loc[df_empl_rev_adj["check_staff"] <0,"check_staff_adj"]=df_empl_rev_adj["fire_rev_rate"]
    df_empl_rev_adj.loc[df_empl_rev_adj["check_staff"] ==0,"check_staff_adj"]=0

    df_empl_rev_adj_pd = pd.pivot_table(df_empl_rev_adj,index=["user_id","Period"],values=["check_staff_adj"] ,aggfunc=np.sum).reset_index()
    # df_employee_mons.to_csv(Dir_student+"/test_employee_mons.csv",sep='|',index=False)
    df_employee_period = pd.pivot_table(df_employee_mons,index=["user_id","Period"],values=["cost_empl_salary_mo","service_empl_num_mo" ] ,aggfunc=np.sum).reset_index()
    df_employee_period.rename(columns={"cost_empl_salary_mo":"cost_empl_salary_pd","service_empl_num_mo":"service_empl_num_pd" },inplace=True)
    df_employee_period_1 = pd.pivot_table(df_employee_mons,index=["user_id","Period",'month'],values=['costAllOther_mo'] ,aggfunc=np.mean).reset_index()
    df_employee_period_1 = pd.pivot_table(df_employee_period_1,index=["user_id","Period"],values=['costAllOther_mo'] ,aggfunc=np.sum).reset_index()
    df_employee_period_1.rename(columns={'costAllOther_mo':'costAllOther_pd'},inplace=True)
    df_employee_period=pd.merge(df_employee_period,df_employee_period_1,on=['user_id','Period'])
    # df_employee_period.to_csv(Dir_student+"/test_emp.csv",sep='|',index=False)
    # Income:
    df_visit = pd.read_csv(Dir_student+"/visits.csv", sep='|', header=None)
    df_visit.columns =['ID','Period','is-active','created_time','index','provider','short_number','medium_number','complex_number','comprehensive_number','user_id']
    df_visit['user_group'] = df_visit.groupby(['user_id']).ngroup()
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Family Practice") ,'short_number']=9
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Family Practice") ,'medium_number']=5
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Family Practice") ,'complex_number']=4
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Family Practice") ,'comprehensive_number']=2

    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Internal Medicine") ,'short_number']=7
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Internal Medicine") ,'medium_number']=5
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Internal Medicine") ,'complex_number']=4
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Internal Medicine") ,'comprehensive_number']= 2

    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Pediatrics") ,'short_number']=9
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Pediatrics") ,'medium_number']=6
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Pediatrics") ,'complex_number']=4
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Pediatrics") ,'comprehensive_number']= 1

    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Nurse Practitioner") ,'short_number']= 7
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Nurse Practitioner") ,'medium_number']= 6
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Nurse Practitioner") ,'complex_number']= 3
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Nurse Practitioner") ,'comprehensive_number']= 1


    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Physician Assistant") ,'short_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Physician Assistant") ,'medium_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Physician Assistant") ,'complex_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Physician Assistant") ,'comprehensive_number']=0

    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Dermatologist") ,'short_number']=8
    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Dermatologist") ,'medium_number']=8
    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Dermatologist") ,'complex_number']=5
    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Dermatologist") ,'comprehensive_number']= 1

    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Cardiologist") ,'short_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Cardiologist") ,'medium_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Cardiologist") ,'complex_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Cardiologist") ,'comprehensive_number']=0

    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="General Surgeon") ,'short_number']=10
    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="General Surgeon") ,'medium_number']=6
    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="General Surgeon") ,'complex_number']=3
    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="General Surgeon") ,'comprehensive_number']= 2
    #
    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Pulmonologist") ,'short_number']=4
    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Pulmonologist") ,'medium_number']=4
    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Pulmonologist") ,'complex_number']=5
    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Pulmonologist") ,'comprehensive_number']= 3

    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Oncologist") ,'short_number']=5
    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Oncologist") ,'medium_number']=4
    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Oncologist") ,'complex_number']=4
    # df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Oncologist") ,'comprehensive_number']= 3


    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Physical Therapist") ,'short_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Physical Therapist") ,'medium_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Physical Therapist") ,'complex_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Physical Therapist") ,'comprehensive_number']=0

    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Dietician") ,'short_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Dietician") ,'medium_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Dietician") ,'complex_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Dietician") ,'comprehensive_number']=0

    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Counselor") ,'short_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Counselor") ,'medium_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Counselor") ,'complex_number']=0
    df_visit.loc[(df_visit["user_id"].isnull()) & (df_visit["provider"] =="Counselor") ,'comprehensive_number']=0

    df_temp_provd = df_provider_mons[['user_id','Period','month','Provider', 'service_prod_num_mo']]
    df_temp_provd.rename(columns={'Provider':"provider"},inplace=True)
    df_visit['provider']=df_visit['provider'].str.lower()
    df_visit.loc[df_visit["user_id"].isnull(),'user_id'] = -999
    df_visit['provider'] = df_visit['provider'].str.lower()
    df_temp_provd['provider'] = df_temp_provd['provider'].str.lower()
    df_visit=pd.merge(df_visit,df_temp_provd, on=['Period','user_id','provider'])

    df_visit['short_number'] = df_visit['short_number']*df_visit['service_prod_num_mo']
    df_visit['medium_number'] = df_visit['medium_number']*df_visit['service_prod_num_mo']
    df_visit['complex_number'] = df_visit['complex_number']*df_visit['service_prod_num_mo']
    df_visit['comprehensive_number'] = df_visit['comprehensive_number']*df_visit['service_prod_num_mo']
    # df_visit_byProvider = df_visit.copy()
    # df_visit_byProvider["tot_visHr_mo"] = (df_visit_byProvider['short_number']*10 + df_visit_byProvider['medium_number']*20 + df_visit_byProvider['complex_number']*30 + df_visit_byProvider['comprehensive_number']*45)/60*22
    # df_provider_mons.rename(columns={'Provider': 'provider'}, inplace=True)
    #
    # df_provider_mons["provider"] = df_provider_mons["provider"].str.lower()
    # df_visit_byProvider["provider"] = df_visit_byProvider["provider"].str.lower()
    # df_prod_vt = pd.merge(df_provider_mons, df_visit_byProvider, on=['Period','user_id','provider'])
    df_prod_vt = df_visit.copy()
    df_prod_vt = df_prod_vt.drop(['ID', 'user_group', 'is-active', 'created_time','index'],axis=1)
    df_prod_vt["tot_visHr_mo"] = (df_prod_vt['short_number']*10 + df_prod_vt['medium_number']*20 + df_prod_vt['complex_number']*30 + df_prod_vt['comprehensive_number']*45)/60*22

    df_prod_vt["service_prod_hrs_mo"] = df_prod_vt["service_prod_num_mo"]*8*22
    df_prod_vt["eval_service_hrs"] = df_prod_vt["service_prod_hrs_mo"] - df_prod_vt["tot_visHr_mo"]
    # df_prod_vt.to_csv(Dir_student+"/test4.csv",sep="|",index=False)
    # maximum availablity:
    df_prod_vt_less = df_prod_vt[df_prod_vt["eval_service_hrs"]<0].copy()
    df_prod_vt_norm = df_prod_vt[df_prod_vt["eval_service_hrs"]>=0].copy()
    df_prod_vt_pd0 = df_prod_vt[df_prod_vt["Period"]==0].copy()

    df_prod_vt_less_fix = pd.merge(df_prod_vt_less,df_prod_vt_pd0[['provider','month','short_number', 'medium_number', 'complex_number',
           'comprehensive_number']],on = ['provider','month'])
    # df_prod_vt_less_fix.to_csv(Dir_student+"/test.csv",sep="|",index=False)
    df_prod_vt_less_fix["short_number_x"]=df_prod_vt_less_fix["short_number_y"]
    df_prod_vt_less_fix["medium_number_x"]=df_prod_vt_less_fix["medium_number_y"]
    df_prod_vt_less_fix["complex_number_x"]=df_prod_vt_less_fix["complex_number_y"]
    df_prod_vt_less_fix["comprehensive_number_x"]=df_prod_vt_less_fix["comprehensive_number_y"]
    df_prod_vt_less_fix = df_prod_vt_less_fix.drop(["short_number_y","medium_number_y", "complex_number_y","comprehensive_number_y" ],axis=1)
    df_prod_vt_less_fix.rename(columns={"short_number_x": 'short_number', "medium_number_x":"medium_number","complex_number_x":"complex_number","comprehensive_number_x":"comprehensive_number"}, inplace=True)

    df_prod_vt_adj = pd.concat([df_prod_vt_less_fix,df_prod_vt_norm],axis=0,ignore_index=True)

    df_prod_vt_adj.loc[df_prod_vt_adj["user_id"].isnull(),'user_id'] = -999
    df_prod_vt_adj["short_number_mo"] = df_prod_vt_adj["short_number"]*22
    df_prod_vt_adj["medium_number_mo"] = df_prod_vt_adj["medium_number"]*22
    df_prod_vt_adj["complex_number_mo"] = df_prod_vt_adj["complex_number"]*22
    df_prod_vt_adj["compre_number_mo"] = df_prod_vt_adj["comprehensive_number"]*22
    # df_prod_vt_adj.to_csv(Dir_student+"/test5.csv",sep="|",index=False)
    df_prod_vt_adj.loc[(df_prod_vt_adj['provider'] != 'nurse practitioner') &
                       (df_prod_vt_adj['provider'] != 'physician assistant'),
                       'Prod_NP_PA'] = 'Other'
    df_prod_vt_adj.loc[(df_prod_vt_adj['provider'] == 'nurse practitioner'),
                       'Prod_NP_PA'] = 'NP'
    df_prod_vt_adj.loc[(df_prod_vt_adj['provider'] == 'physician assistant'),
                       'Prod_NP_PA'] = 'PA'
    df_prod_vt_adj_85 = pd.pivot_table(df_prod_vt_adj, index=["user_id", "Period", "Prod_NP_PA"],
                                       values=["short_number_mo", "medium_number_mo", "complex_number_mo",
                                               "compre_number_mo"], aggfunc=np.sum).reset_index()

    df_prod_vt_adj_85_Other = df_prod_vt_adj_85[df_prod_vt_adj_85['Prod_NP_PA'] == 'Other']

    df_prod_vt_adj_85_PA = df_prod_vt_adj_85[df_prod_vt_adj_85['Prod_NP_PA'] == 'PA']
    df_prod_vt_adj_85_NP = df_prod_vt_adj_85[df_prod_vt_adj_85['Prod_NP_PA'] == 'NP']

    df_prod_vt_adj_85_Other_PA = df_prod_vt_adj_85_Other.merge(df_prod_vt_adj_85_PA, on=['user_id', 'Period'])
    df_prod_vt_adj_85_Other_PA.loc[df_prod_vt_adj_85_Other_PA['short_number_mo_x'] * 0.85 < df_prod_vt_adj_85_Other_PA[
        'short_number_mo_y'], 'short_number_mo_y'] = df_prod_vt_adj_85_Other_PA['short_number_mo_x'] * 0.85
    df_prod_vt_adj_85_Other_PA.loc[df_prod_vt_adj_85_Other_PA['medium_number_mo_x'] * 0.85 < df_prod_vt_adj_85_Other_PA[
        'medium_number_mo_y'], 'medium_number_mo_y'] = df_prod_vt_adj_85_Other_PA['medium_number_mo_x'] * 0.85
    df_prod_vt_adj_85_Other_PA.loc[df_prod_vt_adj_85_Other_PA['compre_number_mo_x'] * 0.85 < df_prod_vt_adj_85_Other_PA[
        'compre_number_mo_y'], 'compre_number_mo_y'] = df_prod_vt_adj_85_Other_PA['compre_number_mo_x'] * 0.85
    df_prod_vt_adj_85_Other_PA.loc[
        df_prod_vt_adj_85_Other_PA['complex_number_mo_x'] * 0.85 < df_prod_vt_adj_85_Other_PA[
            'complex_number_mo_y'], 'complex_number_mo_y'] = df_prod_vt_adj_85_Other_PA['complex_number_mo_x'] * 0.85
    df_prod_vt_adj_85_PA_adj = df_prod_vt_adj_85_PA.merge(df_prod_vt_adj_85_Other_PA, on=['user_id', 'Period'])
    df_prod_vt_adj_85_PA_adj = df_prod_vt_adj_85_PA_adj[
        ['user_id', 'Period', 'Prod_NP_PA', 'short_number_mo_y', 'medium_number_mo_y', 'compre_number_mo_y',
         'complex_number_mo_y']]
    df_prod_vt_adj_85_PA_adj.rename(
        columns={"short_number_mo_y": "short_number_mo", "medium_number_mo_y": "medium_number_mo",
                 "compre_number_mo_y": "compre_number_mo", "complex_number_mo_y": "complex_number_mo"}, inplace=True)
    df_prod_vt_adj_85_Other_NP = df_prod_vt_adj_85_Other.merge(df_prod_vt_adj_85_NP, on=['user_id', 'Period'])
    df_prod_vt_adj_85_Other_NP.loc[df_prod_vt_adj_85_Other_NP['short_number_mo_x'] * 0.85 < df_prod_vt_adj_85_Other_NP[
        'short_number_mo_y'], 'short_number_mo_y'] = df_prod_vt_adj_85_Other_NP['short_number_mo_x'] * 0.85
    df_prod_vt_adj_85_Other_NP.loc[df_prod_vt_adj_85_Other_NP['medium_number_mo_x'] * 0.85 < df_prod_vt_adj_85_Other_NP[
        'medium_number_mo_y'], 'medium_number_mo_y'] = df_prod_vt_adj_85_Other_NP['medium_number_mo_x'] * 0.85
    df_prod_vt_adj_85_Other_NP.loc[df_prod_vt_adj_85_Other_NP['compre_number_mo_x'] * 0.85 < df_prod_vt_adj_85_Other_NP[
        'compre_number_mo_y'], 'compre_number_mo_y'] = df_prod_vt_adj_85_Other_NP['compre_number_mo_x'] * 0.85
    df_prod_vt_adj_85_Other_NP.loc[
        df_prod_vt_adj_85_Other_NP['complex_number_mo_x'] * 0.85 < df_prod_vt_adj_85_Other_NP[
            'complex_number_mo_y'], 'complex_number_mo_y'] = df_prod_vt_adj_85_Other_NP['complex_number_mo_x'] * 0.85
    df_prod_vt_adj_85_NP_adj = df_prod_vt_adj_85_NP.merge(df_prod_vt_adj_85_Other_NP, on=['user_id', 'Period'])
    df_prod_vt_adj_85_NP_adj = df_prod_vt_adj_85_NP_adj[
        ['user_id', 'Period', 'Prod_NP_PA', 'short_number_mo_y', 'medium_number_mo_y', 'compre_number_mo_y',
         'complex_number_mo_y']]
    df_prod_vt_adj_85_NP_adj.rename(
        columns={"short_number_mo_y": "short_number_mo", "medium_number_mo_y": "medium_number_mo",
                 "compre_number_mo_y": "compre_number_mo", "complex_number_mo_y": "complex_number_mo"}, inplace=True)

    df_prod_vt_adj_85_all = pd.concat([df_prod_vt_adj_85_Other, df_prod_vt_adj_85_PA_adj, df_prod_vt_adj_85_NP_adj])
    # df_prod_vt_adj
    df_prod_vt_adj_period = pd.pivot_table(df_prod_vt_adj_85_all, index=["user_id", "Period"],
                                           values=["short_number_mo", "medium_number_mo", "complex_number_mo",
                                                   "compre_number_mo"], aggfunc=np.sum).reset_index()

    df_prod_vt_adj_period.rename(columns={"short_number_mo":"short_number_pd","medium_number_mo":"medium_number_pd","complex_number_mo":"complex_number_pd","compre_number_mo":"compre_number_pd"},inplace=True)

    df_payer = pd.read_csv(Dir_student+"/payerMix.csv", sep='|', header=None)
    df_payer.columns =['ID','Period','is-active','created_time','index','Payer','Current_number','New_number','user_id']
    # df_payer.to_csv(Dir_student+"/test_payer_0.csv",sep="|",index=False)
    # df_payer = df_payer[df_payer["user_id"]>0]
    df_payer.loc[df_payer["New_number"] >df_payer['Current_number']+0.01,'New_number'] = df_payer['Current_number']
    df_payer.loc[df_payer["user_id"].isnull(),'user_id'] = -999
    df_payer['user_group'] = df_payer.groupby(['user_id']).ngroup()
    # df_payer.to_csv(Dir_student+"/test_payer_1.csv",sep="|",index=False)
    df_payer.loc[df_payer["user_id"]==-999,'New_number']=df_payer["Current_number"].copy()
    # df_payer.to_csv(Dir_student+"/test_payer_ori.csv",sep="|",index=False)
    # CHECK THE FOLLOWING COMMAND!!!
    # df_payer["New_number"] = df_payer["Current_number"]

    # short visits:
    df_payer.loc[df_payer["Payer"]=='Self Pay (No insurance)','short_pay_perTime'] = 48.00
    df_payer.loc[df_payer["Payer"]=='Medicare','short_pay_perTime'] = 50.83
    df_payer.loc[df_payer["Payer"]=='Medicaid','short_pay_perTime'] = 45.00
    df_payer.loc[df_payer["Payer"]=='Private Insurance','short_pay_perTime'] = 52.00
    df_payer.loc[df_payer["user_id"].isnull(),'New_number']=df_payer["Current_number"]
    df_payer.loc[df_payer["New_number"].isnull(),'New_number']=0
    df_payer["short_pay_once"] = df_payer['New_number'] * df_payer['short_pay_perTime']
    # df_payer["short_year"] = df_payer["short_once"] * 264

    # Medium visits:
    df_payer.loc[df_payer["Payer"]=='Self Pay (No insurance)','medium_pay_perTime'] = 75
    df_payer.loc[df_payer["Payer"]=='Medicare','medium_pay_perTime'] = 83
    df_payer.loc[df_payer["Payer"]=='Medicaid','medium_pay_perTime'] = 70
    df_payer.loc[df_payer["Payer"]=='Private Insurance','medium_pay_perTime'] = 90
    df_payer["medium_pay_once"] = df_payer['New_number'] * df_payer['medium_pay_perTime']
    # df_payer["medium_year"] = df_payer["medium_once"] * 264

    # Complex visits:
    df_payer.loc[df_payer["Payer"]=='Self Pay (No insurance)','complex_pay_perTime'] = 185
    df_payer.loc[df_payer["Payer"]=='Medicare','complex_pay_perTime'] = 185
    df_payer.loc[df_payer["Payer"]=='Medicaid','complex_pay_perTime'] = 150
    df_payer.loc[df_payer["Payer"]=='Private Insurance','complex_pay_perTime'] = 225
    df_payer["complex_pay_once"] = df_payer['New_number'] * df_payer['complex_pay_perTime']
    # df_payer["complex_year"] = df_payer["complex_once"] * 264

    # Comprehensive visits:
    df_payer.loc[df_payer["Payer"]=='Self Pay (No insurance)','compre_pay_perTime'] = 225
    df_payer.loc[df_payer["Payer"]=='Medicare','compre_pay_perTime'] = 228
    df_payer.loc[df_payer["Payer"]=='Medicaid','compre_pay_perTime'] = 185
    df_payer.loc[df_payer["Payer"]=='Private Insurance','compre_pay_perTime'] = 265
    df_payer["compre_pay_once"] = df_payer['New_number'] * df_payer['compre_pay_perTime']
    # df_payer.to_csv(Dir_student+"/test_payer.csv",sep="|",index=False)
    # df_payer["compre_year"] = df_payer["compre_once"] * 264
    # pay across different payers:
    df_payer_period =  pd.pivot_table(df_payer,index=["user_id","Period"],values=["short_pay_once","medium_pay_once","complex_pay_once",'compre_pay_once'] ,aggfunc=np.sum).reset_index()
    # df_payer_period.to_csv(Dir_student+"/test_payer_period.csv",sep="|",index=False)
    # df_prod_vt_adj_period.to_csv(Dir_student+"/test_prod_vt_adj_period.csv",sep="|",index=False)
    df_visit_income = pd.merge(df_payer_period, df_prod_vt_adj_period, on=['Period','user_id'])
    # short_pay_once indicates a mixed payment
    df_visit_income["short_pay_pd"] = df_visit_income["short_pay_once"] * df_visit_income["short_number_pd"]
    df_visit_income["medium_pay_pd"] = df_visit_income["medium_pay_once"] * df_visit_income["medium_number_pd"]
    df_visit_income["complex_pay_pd"] = df_visit_income["complex_pay_once"] * df_visit_income["complex_number_pd"]
    df_visit_income["compre_pay_pd"] = df_visit_income["compre_pay_once"] * df_visit_income["compre_number_pd"]
    df_visit_income["all_visits_pay_pd"] = df_visit_income["short_pay_pd"]+df_visit_income["medium_pay_pd"]+df_visit_income["complex_pay_pd"]+df_visit_income["compre_pay_pd"]
    df_visit_income = df_visit_income.sort_values(by = ["Period","user_id"]).drop_duplicates(subset=["Period","user_id"])[['Period','user_id','all_visits_pay_pd']]

    # ========================================================================
    # CAPITATION MODEL: Calculate capitation revenue for primary care providers
    # ========================================================================

    # Get provider counts by type for capitation calculation
    df_provider_mons_lower = df_provider_mons.copy()
    df_provider_mons_lower['Provider'] = df_provider_mons_lower['Provider'].str.lower()

    # Aggregate provider counts by period for capitated providers
    df_capitated_providers = df_provider_mons_lower[
        (df_provider_mons_lower['Provider'] == 'internal medicine') |
        (df_provider_mons_lower['Provider'] == 'family practice') |
        (df_provider_mons_lower['Provider'] == 'pediatrics') |
        (df_provider_mons_lower['Provider'] == 'nurse practitioner') |
        (df_provider_mons_lower['Provider'] == 'physician assistant')
    ].copy()

    # Calculate monthly capitation revenue per provider
    df_capitated_providers['cap_rev_mo'] = 0.0

    # Pediatrics: $15 PMPM
    df_capitated_providers.loc[df_capitated_providers['Provider'] == 'pediatrics', 'cap_rev_mo'] = \
        df_capitated_providers['service_prod_num_mo'] * panel_size * pmpm_pediatric

    # Adult providers (Internal Medicine, Family Practice, NP, PA): $20 PMPM
    df_capitated_providers.loc[
        (df_capitated_providers['Provider'] == 'internal medicine') |
        (df_capitated_providers['Provider'] == 'family practice') |
        (df_capitated_providers['Provider'] == 'nurse practitioner') |
        (df_capitated_providers['Provider'] == 'physician assistant'),
        'cap_rev_mo'
    ] = df_capitated_providers['service_prod_num_mo'] * panel_size * pmpm_adult

    # Aggregate to period level (sum across 3 months)
    df_capitation_revenue = pd.pivot_table(
        df_capitated_providers,
        index=["user_id", "Period"],
        values=["cap_rev_mo"],
        aggfunc=np.sum
    ).reset_index()

    df_capitation_revenue.rename(columns={'cap_rev_mo': 'capitation_rev_pd'}, inplace=True)

    # Merge capitation revenue with visit income
    # For capitated providers, we REPLACE visit revenue with capitation revenue
    df_visit_income = pd.merge(df_visit_income, df_capitation_revenue, on=['Period', 'user_id'], how='left')
    df_visit_income['capitation_rev_pd'].fillna(0, inplace=True)

    # Replace fee-for-service visit revenue with capitation revenue
    # (Capitation covers all primary care visits)
    df_visit_income["all_visits_pay_pd"] = df_visit_income["capitation_rev_pd"]

    # df_visit_income.to_csv(Dir_student+"/testPay.csv",sep="|",index=False)
    # df_visit_income_sub.to_csv(Dir_student+"/test.csv",sep="|",index=False)
    # df_visit_income = pd.merge(df_prod_empl_vt, df_visit_income, on=['Period','user_id'])

    # check addon services:
    df_other_visit = pd.read_csv(Dir_student + "/otherRevenue.csv",sep='|',header=None)
    df_other_visit.columns = ['ID','Period','is-active','created_time','index','NewServices','New_number','user_id','Current']
    df_other_visit.loc[df_other_visit["user_id"].isnull(),'user_id'] = -999
    df_other_visit.drop(columns=['ID', 'is-active', 'created_time', 'index'],inplace=True)
    df_other_visit.loc[(df_other_visit["Period"]==0)& (df_other_visit['user_id']==-999.0) & (df_other_visit["NewServices"]=='Lab Draws'), 'New_number']=30
    df_other_visit.loc[(df_other_visit["Period"]==0)& (df_other_visit['user_id']==-999.0) & (df_other_visit["NewServices"]=='Lab Tests'), 'New_number']=25

    df_addon_parm = pd.read_csv(Dir_student +"/addon_parm.csv",sep='|')
    df_other_visit_parm = pd.merge(df_other_visit,df_addon_parm,left_on=df_other_visit["NewServices"].str.lower(), right_on=df_addon_parm["NewServices"].str.lower(),how='left')
    df_other_visit_parm.drop(columns=['key_0','NewServices_y'],inplace=True)
    df_other_visit_parm.rename(columns={'NewServices_x':'NewServices'},inplace=True)

    df_addon = pd.read_csv(Dir_student+"/addon.csv", sep='|', header=None)
    df_addon.columns = ['ID','Period','is-active','created_time','index','NewServices','Current_number','Addon_ind','user_id']
    # df_addon = df_addon[df_addon["user_id"]>0]
    df_addon.loc[df_addon["user_id"].isnull(),'Addon_ind']=0
    df_addon.loc[df_addon["user_id"].isnull(),'user_id'] = -999
    df_addon.drop(columns=['ID',  'is-active', 'created_time', 'index'],inplace=True)
    df_addon.loc[df_addon["NewServices"]=='Cardiac Echo',"NewServices"]='Echo'
    df_addon.loc[df_addon["NewServices"]=='Cardiac stress test',"NewServices"]='Stress Test'
    df_addon.loc[df_addon["NewServices"]=='Physical Therapy',"NewServices"]='Physical therapy visit'
    df_addon.loc[df_addon["NewServices"]=='Physical therapy assistant',"NewServices"]='Physical therapy assistant visit'
    df_addon.loc[df_addon["NewServices"]=='Dietician',"NewServices"]='Dietician visits'

    df_addon['NewServices']=df_addon['NewServices'].str.lower()
    df_other_visit_parm['NewServices']=df_other_visit_parm['NewServices'].str.lower()
    df_addon_all = pd.merge(df_other_visit_parm, df_addon, on=['NewServices','Period','user_id'],how='left' )
    # df_addon_all['user_group'] = df_addon_all.groupby(['user_id']).ngroup()

    df_addon_all['other_rev_mo']=df_addon_all['New_number']*df_addon_all['Fee/Visit']*22

    df_addon_all_mo1 = df_addon_all.copy()
    df_addon_all_mo1["month"] = 1
    df_addon_all_mo1.loc[df_addon_all_mo1["New_number"] ==df_addon_all_mo1["Current_number"],"Equipment ( one time cost)"]=0

    df_addon_all_mo2 = df_addon_all_mo1.copy()
    df_addon_all_mo2["month"] = 2
    df_addon_all_mo2.loc[df_addon_all_mo2["NewServices"] !="MRI","Equipment ( one time cost)"]=0

    df_addon_all_mo3 = df_addon_all_mo2.copy()
    df_addon_all_mo3["month"] = 3

    df_addon_all_mo4 = df_addon_all_mo2.copy()
    df_addon_all_mo4["month"] = 4

    df_addon_all_mo5 = df_addon_all_mo2.copy()
    df_addon_all_mo5["month"] = 5

    df_addon_all_mo6 = df_addon_all_mo2.copy()
    df_addon_all_mo6["month"] = 6

    if game_period==1:
        df_addon_all_mons = pd.concat([df_addon_all_mo1,df_addon_all_mo2,df_addon_all_mo3],axis=0,ignore_index=True)
    else:
        df_addon_all_mons = pd.concat([df_addon_all_mo1,df_addon_all_mo2,df_addon_all_mo3],axis=0,ignore_index=True)

    # !!!
    # if it's MRI or other addon services, * by addon_ind;
    # if not the 4 services, check employee.
    # df_addon_all_mons["income_addon_pd"] = df_addon_all_mons["New_number"]* 22* df_addon_all_mons["Addon_ind"]

    df_addon_all_mons['NumOfStaffRequired'] = 1
    df_addon_all_mons.loc[df_addon_all_mons['NewServices'] == 'echo', 'NumOfStaffRequired'] = (
                df_addon_all_mons['New_number'] / 10).apply(np.ceil)
    df_addon_all_mons.loc[df_addon_all_mons['NewServices'] == 'stress test', 'NumOfStaffRequired'] = (
                df_addon_all_mons['New_number'] / 10).apply(np.ceil)
    df_addon_all_mons.loc[df_addon_all_mons['NewServices'] == 'mri', 'NumOfStaffRequired'] = (
                df_addon_all_mons['New_number'] / 24).apply(np.ceil)

    df_addon_all_mons.loc[df_addon_all_mons['NewServices'] == 'physical therapy visit', 'NumOfStaffRequired'] = (
                df_addon_all_mons['New_number'] / 12).apply(np.ceil)
    df_addon_all_mons.loc[
        df_addon_all_mons['NewServices'] == 'physical therapy assistant visit', 'NumOfStaffRequired'] = (
                df_addon_all_mons['New_number'] / 24).apply(np.ceil)
    df_addon_all_mons.loc[df_addon_all_mons['NewServices'] == 'x-ray', 'NumOfStaffRequired'] = (
                df_addon_all_mons['New_number'] / 15).apply(np.ceil)
    df_addon_all_mons.loc[df_addon_all_mons['NewServices'] == 'ekg', 'NumOfStaffRequired'] = (
                df_addon_all_mons['New_number'] / 8).apply(np.ceil)
    df_addon_all_mons.loc[
        df_addon_all_mons['NewServices'] == 'office procedures (suture wound, cyst removal)', 'NumOfStaffRequired'] = (
                df_addon_all_mons['New_number'] / 5).apply(np.ceil)
    df_addon_all_mons.loc[df_addon_all_mons['NewServices'] == 'biopsy', 'NumOfStaffRequired'] = (
                df_addon_all_mons['New_number'] / 5).apply(np.ceil)
    df_addon_all_mons.loc[df_addon_all_mons['NewServices'] == 'vaccinations (children)', 'NumOfStaffRequired'] = (
                df_addon_all_mons['New_number'] / 8).apply(np.ceil)
    df_addon_all_mons.loc[df_addon_all_mons['NewServices'] == 'vaccinations (adults)', 'NumOfStaffRequired'] = (
                df_addon_all_mons['New_number'] / 10).apply(np.ceil)

    df_addon_all_mons.loc[df_addon_all_mons['NewServices'] == 'counselor', 'NumOfStaffRequired'] = (
                df_addon_all_mons['New_number'] / 7).apply(np.ceil)
    df_addon_all_mons.loc[df_addon_all_mons['NewServices'] == 'dietician visits', 'NumOfStaffRequired'] = (
                df_addon_all_mons['New_number'] / 16).apply(np.ceil)


    df_addon_all_mons["cost_addon_mo"] = (df_addon_all_mons["Space"] + df_addon_all_mons["Labor"] * df_addon_all_mons[
        "NumOfStaffRequired"] + df_addon_all_mons["Supplies"]* df_addon_all_mons["NumOfStaffRequired"] + df_addon_all_mons['Equipment ( one time cost)']) * df_addon_all_mons["Addon_ind"]
    df_addon_all_period = pd.pivot_table(df_addon_all_mons, index=["user_id", "Period"],
                                         values=["other_rev_mo", "cost_addon_mo"], aggfunc=np.sum).reset_index()
    df_addon_all_period.rename(columns={'cost_addon_mo': 'cost_addon_pd', 'other_rev_mo': 'rev_other_addon_pd'},
                               inplace=True)
    # df_provider_period.to_csv(Dir_student+"/test00.csv",sep="|",index=False)
    # df_employee_period.to_csv(Dir_student+"/test0E.csv",sep="|",index=False)

    df_all = pd.merge(df_provider_period,df_employee_period,on=['Period','user_id'])

    df_all["effcy"] = df_all["service_empl_num_pd"]/df_all["service_prod_num_pd"]
    df_all.loc[df_all['Period']==0,'sudo_emp']=df_all["service_empl_num_pd"]
    df_all.loc[df_all['Period']>0,'sudo_emp']=df_all["service_prod_num_pd"]*3.5

    df_all['emp_diff']=(df_all['sudo_emp']-df_all["service_empl_num_pd"])*52971/4
    df_all.loc[df_all['emp_diff'] < 0, 'cost_empl_salary_pd'] = df_all['cost_empl_salary_pd']
    df_all.loc[df_all['emp_diff'] >0, 'cost_empl_salary_pd'] = df_all['cost_empl_salary_pd'] + df_all['emp_diff']

    # df_all["effcy"] = collection_pam_eff
    # df_all.loc[df_all["effcy"]>4.25,'CollRatio'] = collection_pam_over
    # df_all.loc[df_all["effcy"]<3.5,'CollRatio'] = collection_pam_low
    # df_all["effcy"] = 75%
    df_all['CollRatio'] = collection_pam_eff

    df_all = pd.merge(df_all,df_visit_income,on=['Period','user_id'])
    df_all = pd.merge(df_all,df_addon_all_period,on=['Period','user_id'])
    df_all = pd.merge(df_all, df_empl_rev_adj_pd, on=['Period','user_id'])
    df_all["TotalBilling_pd"] = df_all["all_visits_pay_pd"] + df_all['rev_other_addon_pd']
    df_all["TotalBilling_adj_pd"] = df_all["TotalBilling_pd"]
    # df_all["Cost_pd"] = df_all["cost_prod_salary_pd"] + df_all["cost_empl_salary_pd"] + df_all["cost_Malpractice_insurance_pd"] + df_all["costAllOther_pd"] +df_all["cost_addon_pd"]
    df_all["Total Expenses"] = df_all["cost_prod_salary_pd"]+df_all["cost_empl_salary_pd"]+df_all["cost_Malpractice_insurance_pd"]+df_all["costAllOther_pd"]+df_all["cost_addon_pd"]+df_all["Add_space_pd"]

    df_all['rev_collect_pd'] = df_all["TotalBilling_adj_pd"] * df_all["CollRatio"]
    df_all['billing_cost_pd'] = df_all["TotalBilling_adj_pd"] * billing_cost
    group_num = df_all["user_id"].unique().shape[0]
    group_list = df_all["user_id"].unique()
    df_all['Expenses']=np.nan
    df_all['Parameters']=np.nan
    df_all["Gross Revenue"] = df_all["rev_collect_pd"]-df_all["billing_cost_pd"]
    df_all["net_revenue_pd"] = df_all["Gross Revenue"] - df_all["Total Expenses"]
    df_all_out = df_all.copy()
    df_all = df_all[['user_id','Period','all_visits_pay_pd','rev_other_addon_pd','TotalBilling_pd','rev_collect_pd','billing_cost_pd',"Gross Revenue", "Expenses","cost_prod_salary_pd",'cost_empl_salary_pd',"Add_space_pd",'cost_Malpractice_insurance_pd',
                     'costAllOther_pd','cost_addon_pd', "Total Expenses",    'net_revenue_pd']]

    df_all.rename(columns={'all_visits_pay_pd':'Capitation Revenue','rev_other_addon_pd':'Other Billings',"TotalBilling_pd":"Total Billings", "rev_collect_pd":"Total Collections",
                            "billing_cost_pd":"Billing Costs", "cost_prod_salary_pd":"Provider salaries","cost_empl_salary_pd":"Employee salaries","cost_Malpractice_insurance_pd":"Malpractice insurance",
                           "costAllOther_pd":"Other costs: rent, telephone and internet, EMR, office supplies, liability insurance"
        ,"net_revenue_pd":"Net Revenue","cost_addon_pd":"Addon Expenses", "service_empl_num_pd":"Staff numbers","service_prod_num_pd":"Provider numbers",'effcy':'Efficiency (staff/providers)',
                     'check_staff_adj':"Staff change adjust", 'CollRatio':"Collection percentage","billing_cost_pd":"Billing cost","Add_space_pd":"Added Space" },inplace=True)
    # df_all.to_csv(Dir_student+"/test.csv",sep="|",index=False)


    cols =['Period', 'Capitation Revenue', 'Other Billings',
           'Total Billings', 'Total Collections', 'Billing cost', 'Gross Revenue', 'Provider salaries', 'Employee salaries','Added Space',
           'Malpractice insurance',
           'Other costs: rent, telephone and internet, EMR, office supplies, liability insurance',
           'Addon Expenses', 'Total Expenses', 'Net Revenue']
    df_all[cols] = df_all[cols].round(0).astype(int)

    # Don't remove existing files - just create new capitation files
    # removeFile = os.listdir(static_dir+'/')
    # for item in removeFile:
    #     if item.endswith("_Capitation.xlsx"):
    #         os.remove(os.path.join(static_dir,item))


    # prepare for the excel files:
    df_provider_mons = df_provider_mons.rename(
        columns={"month": "Month", "Current_number": "Current number", "New_number": "New number",
                 "cost_prod_num_mo": "Payable provider", "service_prod_num_mo": "Billing provider",
                 "cost_Malpractice_insurance_mo": "Cost: Mal_Insurance/mon"
            , "cost_prod_salary_mo": "Cost: Salary/mon", "tot_service_hours_mo": "Prod service hrs/mon"})

    df_provider_mons = df_provider_mons[
        ["user_id", "Period", "Month", "Provider", "Current number", "New number", "Compensation", "Payable provider",
         "Billing provider", "Cost: Mal_Insurance/mon", "Cost: Salary/mon", "Prod service hrs/mon"]]

    df_employee_mons["OtherCost (Tel, Web, EMR, OffSply, LiaIns)"] = df_employee_mons["cost_tel_web_mo"] + \
                df_employee_mons["cost_EMR_mo"] + df_employee_mons["cost_off_sply_mo"] + df_employee_mons["cost_liab_ins_mo"]
    df_employee_mons = df_employee_mons.rename(
        columns={"month": "Month", "Current_number": "Current number", "New_number": "New number",
                 "employee": "Employee",
                 "cost_empl_num_mo": "Payable employee",
                 "service_empl_num_mo": "Billing employee", "cost_empl_salary_mo": "Salary",
                 "cost_rent_mo": "Cost: Rent/mon"})
    df_employee_mons = df_employee_mons[
        ["user_id", "Period", "Month", "Employee", "Current number", "New number", "Compensation", "Payable employee",
         "Billing employee", 'Salary', 'Cost: Rent/mon', "OtherCost (Tel, Web, EMR, OffSply, LiaIns)"]]
    df_prod_vt_adj = df_prod_vt_adj.rename(columns={"month": "Month","provider":"Provider","short_number":"Num of short","medium_number":"Num of medium",
                                                    "complex_number":"Num of complex","comprehensive_number":"Num of comprehensive",
                                                    "service_prod_hrs_mo":"Maximum number of service (hr/month)", "tot_visHr_mo":"Tot vist hrs/mon",
    })
    df_prod_vt_adj = df_prod_vt_adj[["user_id","Period", "Month", "Provider","Num of short", "Num of medium", "Num of complex",
       "Num of comprehensive","Tot vist hrs/mon","Maximum number of service (hr/month)"]]
    df_prod_vt_adj_85_all = df_prod_vt_adj_85_all.rename(columns={"Prod_NP_PA":"Type","complex_number_mo":"Num of complex","compre_number_mo":"Num of comprehensive","medium_number_mo":"Num of medium",
                                          "short_number_mo":"Num of short"})
    df_prod_vt_adj_85_all = df_prod_vt_adj_85_all[["user_id","Period","Type","Num of short","Num of medium","Num of comprehensive","Num of complex"]]
    df_payer = df_payer.rename(columns={"Current_number": "Current number", "New_number": "New number","short_pay_perTime":"Short pay/visit",
                             "medium_pay_perTime":"Medium pay/vist","complex_pay_perTime":"Complex pay/visit", "compre_pay_perTime":"Comprehensive pay/visit"
                             ,"short_pay_once":"Act. short pay/visit", "medium_pay_once":"Act. medium pay/visit","complex_pay_once":"Act. complex pay/visit",
                             "compre_pay_once":"Act. comprehensive pay/visit"})
    df_payer = df_payer.drop(columns=["is-active", "created_time", "index","user_group"])
    df_payer = df_payer[["user_id","Current number","Period", "New number","Short pay/visit", "Medium pay/vist","Complex pay/visit","Comprehensive pay/visit","Act. short pay/visit",
                         "Act. short pay/visit","Act. medium pay/visit","Act. complex pay/visit","Act. comprehensive pay/visit"]]
    df_visit_income["Capitation Revenue/period"] = df_visit_income["capitation_rev_pd"]
    df_visit_income = df_visit_income[["user_id","Period","Capitation Revenue/period"]]
    df_addon_all_mons = df_addon_all_mons.rename(columns={"NewServices":"New services","New_number":"New number", "Current":"Current number",
                                      "Addon_ind":"Addon","other_rev_mo":"Other rev/mon", "month":"Month","NumOfStaffRequired":"Num staff",
                                      "cost_addon_mo":"Additional cost","Equipment ( one time cost)":"Equipment (one time cost)"})
    df_addon_all_mons = df_addon_all_mons[[ 'user_id',"Period","Month","New services","Current number","New number","Addon","Num staff","Equipment (one time cost)",
                                           "Space","Labor","Supplies","Fee/Visit", "Other rev/mon"]]
    for i in range(0,group_num):
        print("group list:",group_list[i])
        df_i = df_all[df_all["user_id"]==group_list[i]].copy()
        # for line_i in range(0,df_i.shape[0]):
        #     print(line_i)
        df_i = df_i.iloc[:1]

        ID = group_list[i].astype(int)
        print("ID:",ID)
        df_i_long = df_i.T
        df_i_long.columns = ['Values']
        df_i_long['Item']=df_i_long.index
        df_i_long = df_i_long[["Item","Values"]]
        if ID<0:
            fileName = static_dir + "/IncomeStatement_Capitation_" + "period0" + ".xlsx"
            writer = pd.ExcelWriter(fileName, engine='xlsxwriter',mode='w')
            df_i_long.to_excel(writer, index=False, sheet_name='0')
            workbook = writer.book
            worksheet = writer.sheets['0']
            writer.save()
            workbook.close

            for j in range(0, group_num):
                ID_0 = group_list[j].astype(int)
                fileName = static_dir + "/IncomeStatement_Capitation_" + str(ID_0) + ".xlsx"
                print('period 0:')
                print(fileName)
                writer = pd.ExcelWriter(fileName,engine='xlsxwriter',mode='w')
                df_i_long.to_excel(writer, index=False, sheet_name='0')
                workbook = writer.book
                worksheet = writer.sheets['0']
                money_fmt = workbook.add_format({'num_format': '$#,##0'})

                worksheet.set_column('A:A', 30)
                worksheet.set_column('B4:B30', 12, money_fmt)
                writer.save()


        if ID>0:
            fileName = static_dir + "/IncomeStatement_Capitation_" + str(ID) + ".xlsx"
            print('period 1:')
            print(fileName)
            # writer = pd.ExcelWriter(fileName, engine='xlsxwriter')
            # df_i_long.to_excel(writer, index=False, sheet_name=str(game_period))
            writer = pd.ExcelWriter(fileName, engine='openpyxl',mode='w')
            df_i_long.to_excel(writer, index=False, sheet_name='1')

            wb = Workbook()
            ws = wb.active

            # workbook = writer.book
            # worksheet = writer.sheets[str(game_period)]
            # money_fmt = workbook.add_format({'num_format': '$#,##0'})
            # worksheet.set_column('A:A', 30)
            # worksheet.set_column('B4:B30', 12, money_fmt)
            writer.save()


    # for periods >1:
    for i in range(0, group_num):
        # print(group_list[i])
        df_i = df_all[df_all["user_id"] == group_list[i]].copy()
        df_Pd0 = df_all[(df_all["user_id"] == -999) & (df_all["Period"] == 0)].copy()
        df_Pd0["user_id"] = group_list[i].astype(int)
        df_i = df_Pd0.append(df_i)
        ID = group_list[i].astype(int)
        if ID > 0:
            # for line_i in range(2, df_i.shape[0] + 1):
            #     print(line_i)
            df_i_p = df_i
            df_i_long = df_i_p.T
            df_i_long['Item'] = df_i_long.index
            cols = df_i_long.columns.tolist()
            Newcols = cols[-1:] + cols[:-1]
            df_i_long = df_i_long[Newcols]
            # df_i_long.columns = df_i_long[df_i_long["Item"]=="Period"]+str('Values')
            Period_cols = df_i_long[df_i_long["Item"] == "Period"].values.tolist()
            Period_cols = Period_cols[0][1:]
            Period_cols = [int(interger) for interger in Period_cols]
            Newcols = ["Item"] + Period_cols
            df_i_long.columns = Newcols

            fileName = static_dir + "/IncomeStatement_Capitation_" + str(ID) + ".xlsx"
            writer = pd.ExcelWriter(fileName, engine='openpyxl', mode='w')

            # writer = pd.ExcelWriter(fileName, engine='xlsxwriter',mode='A')
            df_i_long.to_excel(writer, index=False, sheet_name=str("Statement"))

            df_provider_mons[(df_provider_mons["user_id"] == group_list[i]) | (df_provider_mons["user_id"] == -999.0 ) ].copy().to_excel(writer, sheet_name='Provider')
            df_employee_mons[(df_employee_mons["user_id"] == group_list[i]) |  (df_employee_mons["user_id"] == -999.0 )].copy().to_excel(writer, sheet_name='Employee')
            df_prod_vt_adj[(df_prod_vt_adj["user_id"] == group_list[i] ) |  (df_prod_vt_adj["user_id"] == -999.0 )].copy().to_excel(writer, sheet_name='Visits')
            df_prod_vt_adj_85_all[(df_prod_vt_adj_85_all["user_id"] == group_list[i] ) |  (df_prod_vt_adj_85_all["user_id"] == -999.0 )].copy().to_excel(writer, sheet_name='Visits_Adjust')
            df_payer[( df_payer["user_id"] == group_list[i]) | (df_payer["user_id"] == -999.0)].copy().to_excel(writer, sheet_name='PayerMix')
            df_visit_income[( df_visit_income["user_id"] == group_list[i] ) | (df_visit_income["user_id"] == -999.0)].copy().to_excel(writer, sheet_name='Capitation_Revenue')
            df_addon_all_mons[(df_addon_all_mons["user_id"] == group_list[i]) |  (df_addon_all_mons["user_id"] == -999.0)].copy().to_excel(writer, sheet_name='Addon')

            workbook = writer.book
            writer.save()
            workbook.close
    #
    # # --------------------------------------------------export data------------------------------------------
    parm_file = static_dir + "/Details_Capitation.xlsx"
    writer = pd.ExcelWriter(parm_file, engine='xlsxwriter')
    df_provider_mons.to_excel(writer, sheet_name='Provider_mon')
    df_provider_period.to_excel(writer, sheet_name='Provider_pd')
    df_employee_mons.to_excel(writer, sheet_name='Employee_mon')
    df_employee_period.to_excel(writer, sheet_name='Employee_pd')
    df_prod_vt_adj.to_excel(writer, sheet_name='Visits_moN')
    df_prod_vt_adj_85_all.to_excel(writer, sheet_name='Visits_adj')
    df_prod_vt_adj_period.to_excel(writer, sheet_name='Visits_adj_pd')
    df_payer.to_excel(writer, sheet_name='PayerMix')
    df_visit_income.to_excel(writer, sheet_name='Capitation_Revenue')
    df_addon_all_mons.to_excel(writer, sheet_name='Addon')
    df_all.to_excel(writer, sheet_name='IncomeStatement')
    writer.save()
    writer.close()
if __name__ == "__main__":
    main()

Robert. R. Karpman,M.D.,M.B.A
Professor of Practice, Applied Economics and Management
Dyson School of Applied Management
Cornell S.C. Johnson College of Business
411 Warren Hall, Ithaca,N.Y.
RK395@Cornell.edu



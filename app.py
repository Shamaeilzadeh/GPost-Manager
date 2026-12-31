from datetime import date
from pathlib import Path
import ctypes
import os
from decimal import Decimal
import sqlite3
import sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import webbrowser

from storage import Store, address, email, clean, number, day, price, workbook, parse_import

BG, PAPER, INK, MUTED, DARK, AMBER = '#f7f8fa','#ffffff','#191c22','#56606e','#181d26','#f6b94f'
BASE = Path(sys.executable if getattr(sys,'frozen',False) else __file__).resolve().parent

class App:
    def __init__(self, root, store):
        self.root, self.store = root, store
        root.title('Siavash')
        self.logo = tk.PhotoImage(file=Path(__file__).with_name('Siavash-Logo.png'))
        root.iconphoto(True,self.logo)
        root.geometry('1440x960')
        root.minsize(1100,700)
        root.configure(bg=BG)
        root.option_add('*Font', ('Segoe UI',10))
        style = ttk.Style(root)
        style.theme_use('clam')
        style.configure('Treeview', background=PAPER, fieldbackground=PAPER, foreground=INK,
                        rowheight=43, borderwidth=0, font=('Segoe UI',10))
        style.configure('Treeview.Heading', background='#edf0f4', foreground=INK,
                        padding=8, font=('Segoe UI',10,'bold'))
        style.map('Treeview', background=[('selected','#ffebc5')], foreground=[('selected',INK)])
        style.configure('TEntry', padding=6)
        style.configure('TCombobox', padding=5)
        self.nav = tk.Frame(root,bg=DARK,width=232)
        self.nav.pack(side='left',fill='y')
        self.nav.pack_propagate(False)
        brand=tk.Frame(self.nav,bg=DARK)
        brand.pack(fill='x',padx=22,pady=(20,38))
        tk.Label(brand,image=self.logo,bg=DARK).pack(side='left',padx=(0,12))
        tk.Label(brand,text='Siavash',bg=DARK,fg=PAPER,font=('Segoe UI',13,'bold')).pack(anchor='w')
        tk.Label(brand,text='Link Partnerships',bg=DARK,fg='#aeb7c6').pack(anchor='w')
        tk.Label(self.nav,text='WORKSPACE',bg=DARK,fg='#aeb7c6',font=('Segoe UI',9)).pack(anchor='w',padx=22,pady=(0,7))
        self.pages = {}
        for label, fn in [('Sites',self.sites),('Contacts',self.contacts),('Published posts',self.posts),
                          ('Import files',self.import_file),('Paste sites',self.paste)]:
            button = tk.Button(self.nav,text=label,command=fn,bg=DARK,fg='#e8ebf0',activebackground='#303947',
                               activeforeground=PAPER,relief='flat',anchor='w',padx=18,pady=9,cursor='hand2')
            button.pack(fill='x',padx=9,pady=2)
            self.pages[label] = button
        workspace=tk.Frame(self.nav,bg='#222a36')
        workspace.pack(side='bottom',fill='x',padx=16,pady=16)
        tk.Label(workspace,text='Local workspace',bg='#222a36',fg=PAPER).pack(anchor='w',padx=13,pady=(7,0))
        tk.Label(workspace,text='Windows desktop',bg='#222a36',fg='#aeb7c6').pack(anchor='w',padx=13,pady=(0,7))
        credit=tk.Button(self.nav,text='ساخته شده توسط Siavash',bg=DARK,fg=AMBER,relief='flat',
                         cursor='hand2',command=lambda:webbrowser.open('https://siavashlab.ir/'))
        credit.pack(side='bottom',anchor='w',padx=16)
        main=tk.Frame(root,bg=BG)
        main.pack(side='left',fill='both',expand=True)
        top=tk.Frame(main,bg=PAPER,height=64,highlightthickness=1,highlightbackground='#e4e7ec')
        top.pack(fill='x')
        top.pack_propagate(False)
        self.breadcrumb=self.label(top,'',bg=PAPER)
        self.breadcrumb.pack(side='left',padx=32)
        tk.Label(top,text='SN',bg='#eef0f4',fg=INK,padx=10,pady=5).pack(side='right',padx=32)
        self.body = tk.Frame(main,bg=BG)
        self.body.pack(fill='both',expand=True,padx=32,pady=28)
        self.filters = [tk.StringVar(value=v) for v in ('','Guest post','','','','','Any','Any')]
        self.sites()

    def btn(self, parent, label, fn, primary=False, side='right'):
        button = tk.Button(parent,text=label,command=fn,bg=AMBER if primary else PAPER,fg=INK,
                           activebackground='#ffe5af',relief='flat',padx=13,pady=7,cursor='hand2')
        button.pack(side=side,padx=(5,0))
        return button

    def label(self,parent,text,size=10,bg=BG,strong=False):
        return tk.Label(parent,text=text,bg=bg,fg=INK if strong else MUTED,
                        font=('Segoe UI',size,'bold' if strong else 'normal'),anchor='w')

    def page(self,active,title,subtitle):
        for widget in self.body.winfo_children():
            widget.destroy()
        for name,button in self.pages.items():
            button.configure(bg='#303947' if name==active else DARK,fg=AMBER if name==active else PAPER)
        self.breadcrumb.configure(text=f'Workspace   /   {active}' + (f'   /   {title}' if active=='Sites' and title!='Sites' else ''))
        bar=tk.Frame(self.body,bg=BG)
        bar.pack(fill='x',pady=(0,7))
        self.label(bar,title,24,strong=True).pack(side='left')
        self.label(self.body,subtitle,11).pack(anchor='w',pady=(0,15))
        return bar

    def toolbar(self,parent):
        bar=tk.Frame(parent,bg=BG)
        bar.pack(fill='x',pady=(0,10))
        return bar

    def control(self,parent,label,var,values=None,width=16):
        box=tk.Frame(parent,bg=BG)
        box.pack(side='left',fill='x',expand=True,padx=(0,7))
        self.label(box,label,strong=True).pack(anchor='w')
        widget=ttk.Combobox(box,textvariable=var,values=values,state='readonly',width=width) if values else ttk.Entry(box,textvariable=var,width=width)
        widget.pack(fill='x',pady=(4,0))
        return widget

    def tree(self,parent,columns,height=10,expand=True):
        frame=tk.Frame(parent,bg=PAPER,highlightthickness=1,highlightbackground='#e4e7ec')
        frame.pack(fill='both',expand=expand,pady=(0,10))
        display=[]
        actions={}
        for key,title,width in columns:
            display.append((key,title,width))
            if key in ('domain','email'):
                action=key+'_action'
                display.append((action,'',28))
                actions[action]=key
        names=[c[0] for c in display]
        tree=ttk.Treeview(frame,columns=names,show='headings',selectmode='browse',height=height)
        tree.columns_spec=columns
        tree.order=None
        tree.rows=[]
        scroll=ttk.Scrollbar(frame,orient='vertical',command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        for key,title,width in display:
            tree.heading(key,text=title,anchor='w' if key=='domain' else 'center')
            tree.column(key,width=width,minwidth=min(60,width),stretch=key not in actions,
                        anchor='w' if key=='domain' else 'center')
            if key not in actions and key!='details':
                tree.heading(key,command=lambda k=key:self.sort_tree(tree,k))
        def cell(event):
            if tree.identify_region(event.x,event.y)!='cell':
                return
            row=tree.identify_row(event.y)
            index=int(tree.identify_column(event.x)[1:])-1
            if index<0 or index>=len(names):
                return
            if names[index]=='details' and row:
                self.site_detail(int(row))
                return 'break'
            key=actions.get(names[index])
            if not row or not key or not tree.set(row,key+'_action'):
                return
            value=tree.set(row,key)
            if key=='email':
                self.copy(value)
            else:
                webbrowser.open(address(value)[1])
            return 'break'
        tree.bind('<Button-1>',cell)
        scroll.pack(side='right',fill='y')
        tree.pack(fill='both',expand=True)
        tree.tag_configure('alt',background='#f8f9fb')
        return tree

    def sort_tree(self,tree,key):
        previous=tree.order
        descending=bool(previous and previous[0]==key and not previous[1])
        tree.order=(key,descending)
        for column,title,_ in tree.columns_spec:
            if column=='details':
                continue
            arrow=(' ↓' if descending else ' ↑') if key==column else ''
            tree.heading(column,text=title+arrow)
        self.populate(tree,tree.rows)

    def populate(self,tree,rows):
        tree.rows=list(rows)
        rows=tree.rows
        if tree.order:
            key,descending=tree.order
            index=next(i for i,c in enumerate(tree.columns_spec) if c[0]==key)
            known=[]
            unknown=[]
            for row in rows:
                value=str(row[1][index]).strip()
                if value in ('','-','—'):
                    unknown.append(row)
                    continue
                if key in ('score','traffic','guest','insertion','paid','links','posts','sites','missing','row_number'):
                    parsed=Decimal(value.split(' · ',1)[0].replace('$','').replace(',',''))
                else:
                    parsed=value.casefold()
                known.append((parsed,row))
            rows=[row for _,row in sorted(known,key=lambda x:x[0],reverse=descending)]+unknown
        selected=self.selected(tree)
        tree.delete(*tree.get_children())
        for i,(ident,values) in enumerate(rows):
            cells=[]
            for (key,_,_),value in zip(tree.columns_spec,values):
                cells.append(value)
                if key=='domain':
                    try:
                        address(value)
                        cells.append('↗')
                    except (ValueError,UnicodeError):
                        cells.append('')
                elif key=='email':
                    cells.append('⧉' if '@' in str(value) else '')
            tree.insert('','end',iid=str(ident),values=cells,tags=('alt',) if i%2 else ())
        if selected and tree.exists(selected):
            tree.selection_set(selected)

    def stats(self,parent,items):
        bar=self.toolbar(parent)
        for label,value,caption in items:
            card=tk.Frame(bar,bg=PAPER,padx=16,pady=12,highlightthickness=1,highlightbackground='#e4e7ec')
            card.pack(side='left',fill='both',expand=True,padx=(0,10))
            self.label(card,label,bg=PAPER).pack(anchor='w')
            self.label(card,str(value),20,bg=PAPER,strong=True).pack(anchor='w')
            self.label(card,caption,9,bg=PAPER).pack(anchor='w')

    def score_bounds(self,lower,upper):
        low,high=number(lower,'score'),number(upper,'score')
        if low is not None and high is not None and low>high:
            raise ValueError('Minimum AS must be less than or equal to maximum AS.')
        return low,high

    def matches_score(self,value,bounds):
        low,high=bounds
        return (low is None and high is None) or (
            value is not None and (low is None or value>=low) and (high is None or value<=high))

    def selected(self,tree):
        return next(iter(tree.selection()),None)

    def act(self,tree,fn):
        ident=self.selected(tree)
        if ident is not None:
            fn(int(ident))

    def search(self,widget,fn):
        widget.bind('<<ComboboxSelected>>',lambda _:fn())
        widget.bind('<KeyRelease>',lambda _:fn())

    def sites(self):
        bar=self.page('Sites','Sites','Compare publisher offers and check Semrush metrics and publication history.')
        self.btn(bar,'Add site',lambda:self.edit_site(None,self.sites),True)
        self.btn(bar,'Paste sites',self.paste)
        self.btn(bar,'Import files',self.import_file)
        all_sites=self.store.directory()
        offers,contacts=self.store.query('SELECT COUNT(DISTINCT site), COUNT(DISTINCT contact) FROM offers')[0]
        stale=sum(bool(r['checked']) and (date.today()-date.fromisoformat(r['checked'])).days>30 for r in all_sites)
        self.stats(self.body,[('Sites with offers',offers,f'Across {contacts:,} contacts'),
                             ('Sites with no guest posts',sum(not r['posts'] for r in all_sites),'Ready to shortlist'),
                             ('Metrics over 30 days old',stale,'Since the last Semrush check')])
        filters=self.toolbar(self.body)
        controls=[('Domain or email',None,21),('Service',('Guest post','Link insertion'),13),
                  ('Max price ($)',None,8),('Min. AS',None,5),('Max. AS',None,5),('Min. traffic',None,8),
                  ('Guest posts',('Any','None','At least one'),12),('Metrics',('Any','Missing','Over 30 days'),13)]
        widgets=[self.control(filters,l,v,a,w) for (l,a,w),v in zip(controls,self.filters)]
        columns=[('domain','Domain',175),('score','Authority',80),('traffic','Organic traffic',112),
                 ('guest','Best guest post',115),('insertion','Best insertion',115),('posts','Posts',65),
                 ('checked','Metrics updated',120),('details','',95)]
        tree=self.tree(self.body,columns)
        actions=self.toolbar(self.body)
        status=self.label(actions,'')
        status.pack(side='left')
        self.btn(actions,'View site',lambda:self.act(tree,self.site_detail),True)
        tree.bind('<Double-1>',lambda _:self.act(tree,self.site_detail))
        def refresh():
            term,service,budget,low,high,traffic,posts,fresh=(v.get().strip() for v in self.filters)
            try:
                limit=number(budget,'price')
                bounds=self.score_bounds(low,high)
                min_traffic=number(traffic,'traffic')
            except ValueError as exc:
                status.configure(text=str(exc))
                return
            field='guest' if service=='Guest post' else 'insertion'
            rows=[]
            for row in all_sites:
                if not self.matches_score(row['score'],bounds):
                    continue
                if term.lower() not in (row['domain']+' '+(row['emails'] or '')).lower():
                    continue
                if any(threshold is not None and (row[key] is None or not comparison(row[key],threshold))
                       for key,threshold,comparison in [(field,limit,int.__le__),
                                                        ('traffic',min_traffic,int.__ge__)]):
                    continue
                if (posts=='None' and row['posts']) or (posts=='At least one' and not row['posts']):
                    continue
                if fresh=='Missing' and all(row[k] is not None for k in ('score','traffic','checked')):
                    continue
                if fresh=='Over 30 days' and (not row['checked'] or (date.today()-date.fromisoformat(row['checked'])).days<=30):
                    continue
                rows.append(row)
            self.populate(tree,[(r['id'],[r['domain'],r['score'] if r['score'] is not None else '—',
                          f"{r['traffic']:,}" if r['traffic'] is not None else '—',price(r['guest']),
                          price(r['insertion']),r['posts'],r['checked'] or '—','View details']) for r in rows])
            status.configure(text=f'{len(rows):,} sites  ·  Click a column to sort')
        for widget in widgets:
            self.search(widget,refresh)
        refresh()

    def record(self,table,ident):
        return self.store.query(f'SELECT * FROM {table} WHERE id=?',(ident,))[0]

    def form(self,title,fields,save,description=''):
        dialog=tk.Toplevel(self.root)
        dialog.title(title)
        dialog.configure(bg=BG)
        dialog.transient(self.root)
        dialog.grab_set()
        frame=tk.Frame(dialog,bg=BG,padx=22,pady=18)
        frame.pack(fill='both',expand=True)
        self.label(frame,title,17,strong=True).pack(anchor='w',pady=(0,8))
        if description:
            self.label(frame,description).pack(anchor='w',pady=(0,8))
        variables=[]
        for label,value in fields:
            var=tk.StringVar(value=clean(value))
            variables.append(var)
            self.label(frame,label,strong=True).pack(anchor='w',pady=(7,3))
            entry=ttk.Entry(frame,textvariable=var,width=54)
            entry.pack(fill='x')
            if len(variables)==1:
                entry.focus_set()
        buttons=tk.Frame(frame,bg=BG)
        buttons.pack(fill='x',pady=(16,0))
        def submit():
            try:
                save(*(v.get() for v in variables))
            except (ValueError,sqlite3.Error,OSError) as exc:
                messagebox.showerror('Could not save',str(exc),parent=dialog)
                return
            dialog.destroy()
        self.btn(buttons,'Save',submit,True)
        self.btn(buttons,'Cancel',dialog.destroy)
        dialog.bind('<Escape>',lambda _:dialog.destroy())
        dialog.bind('<Return>',lambda _:submit())

    def edit_site(self,ident,after):
        r=self.record('sites',ident) if ident is not None else dict(domain='',score=None,traffic=None,checked=None)
        def save(domain,score,traffic,checked):
            domain=address(domain)[0]
            score,traffic=number(score,'score'),number(traffic,'traffic')
            stamp=day(checked)
            if score is None and traffic is None:
                stamp=None
            elif (score,traffic)!=(r['score'],r['traffic']) and stamp==r['checked']:
                stamp=date.today().isoformat()
            with self.store.write():
                if ident is None:
                    self.store.db.execute('INSERT INTO sites(domain,score,traffic,checked) VALUES (?,?,?,?)',(domain,score,traffic,stamp))
                else:
                    self.store.db.execute('UPDATE sites SET domain=?,score=?,traffic=?,checked=? WHERE id=?',(domain,score,traffic,stamp,ident))
            after()
        if ident is None:
            self.form('Add site',[('Domain',r['domain']),('Authority Score (0–100)',r['score']),
                      ('Organic traffic',r['traffic']),('Metrics checked on (YYYY-MM-DD)',r['checked'])],
                      save,'Optional metrics can be filled in after checking Semrush.')
            return

        self.page('Sites','Edit site & metrics','Update the site details and record when its Semrush metrics were checked.')
        layout=self.toolbar(self.body)
        fields=tk.Frame(layout,bg=BG)
        fields.pack(side='left',fill='both',expand=True,padx=(0,16))
        record=tk.Frame(layout,bg=PAPER,padx=16,pady=14,highlightthickness=1,highlightbackground='#e4e7ec')
        record.pack(side='right',anchor='n')
        self.label(record,'Current record',14,bg=PAPER,strong=True).pack(anchor='w')
        self.label(record,'Last metrics update',bg=PAPER).pack(anchor='w',pady=(12,2))
        self.label(record,r['checked'] or '—',18,bg=PAPER,strong=True).pack(anchor='w')
        def panel(title):
            card=tk.Frame(fields,bg=PAPER,padx=16,pady=14,highlightthickness=1,highlightbackground='#e4e7ec')
            card.pack(fill='x',pady=(0,14))
            self.label(card,title,14,bg=PAPER,strong=True).pack(anchor='w',pady=(0,10))
            return card
        domain,score,traffic,checked=(tk.StringVar(value=clean(r[key])) for key in ('domain','score','traffic','checked'))
        self.control(self.toolbar(panel('Site details')),'Domain',domain)
        metrics=panel('Semrush metrics')
        grid=self.toolbar(metrics)
        self.control(grid,'Authority Score (0–100)',score)
        self.control(grid,'Organic traffic',traffic)
        self.control(self.toolbar(metrics),'Metrics checked on (YYYY-MM-DD)',checked)
        self.label(metrics,'Use the date you checked these values in Semrush.',bg=PAPER).pack(anchor='w')
        buttons=self.toolbar(fields)
        def submit():
            try:
                save(domain.get(),score.get(),traffic.get(),checked.get())
            except (ValueError,sqlite3.Error) as exc:
                messagebox.showerror('Could not save',str(exc),parent=self.root)
        self.btn(buttons,'Save changes',submit,True,side='left')
        self.btn(buttons,'Cancel',after,side='left')

    def site_detail(self,sid):
        r=self.record('sites',sid)
        bar=self.page('Sites',r['domain'],'Publisher offers and guest post history.')
        self.btn(bar,'Edit site & metrics',lambda:self.edit_site(sid,lambda:self.site_detail(sid)),True)
        self.btn(bar,'Back to sites',self.sites)
        cards=self.toolbar(self.body)
        for label,value in [('Authority Score',r['score']),('Organic traffic',r['traffic']),('Metrics checked',r['checked'])]:
            card=tk.Frame(cards,bg=PAPER,padx=14,pady=8,highlightthickness=1,highlightbackground='#e4e7ec')
            card.pack(side='left',fill='x',expand=True,padx=(0,7))
            self.label(card,label,bg=PAPER).pack(anchor='w')
            self.label(card,'—' if value is None else f'{value:,}' if isinstance(value,int) else value,18,bg=PAPER,strong=True).pack(anchor='w')
        self.offer_table(sid=sid)
        self.post_table(sid=sid)

    def edit_offer(self,sid,cid,after,existing=False):
        initial=self.store.query('SELECT o.*,c.email,s.domain FROM offers o JOIN contacts c ON o.contact=c.id JOIN sites s ON o.site=s.id WHERE site=? AND contact=?',(sid,cid))
        item=initial[0] if initial else None
        fields=[]
        if sid is None:
            fields.append(('Site domain',''))
        if cid is None:
            fields.append(('Contact email',''))
        fields += [(label,clean(DecimalPrice(item[key])) if item else '') for label,key in
                   [('Guest post price (USD)','guest'),('Link insertion price (USD)','insertion')]]
        def save(*values):
            guest,insertion=(number(v,'price') for v in values[-2:])
            with self.store.write():
                site_id=sid if sid is not None else self.store.site(address(values[0])[0])
                contact_id=cid if cid is not None else self.store.contact(email(values[-3]))
                if not existing and self.store.query('SELECT 1 FROM offers WHERE site=? AND contact=?',(site_id,contact_id)):
                    raise ValueError('This contact already has an offer for this site. Select it and use Edit prices.')
                self.store.db.execute('''INSERT INTO offers VALUES (?,?,?,?) ON CONFLICT(site,contact)
                                      DO UPDATE SET guest=excluded.guest,insertion=excluded.insertion''',
                                      (site_id,contact_id,guest,insertion))
            after()
        self.form('Edit prices' if existing else 'Add offer',fields,save,'Leave either price blank if it has not been quoted.')

    def offer_table(self,sid=None,cid=None):
        is_site=sid is not None
        refresh=lambda:self.site_detail(sid) if is_site else self.contact_detail(cid)
        args=(sid,) if is_site else (cid,)
        where='o.site' if is_site else 'o.contact'
        rows=self.store.query(f'''SELECT o.*,s.domain,s.score,s.traffic,s.checked,c.email FROM offers o
                    JOIN sites s ON s.id=o.site JOIN contacts c ON c.id=o.contact
                    WHERE {where}=? ORDER BY o.guest IS NULL,o.guest,s.domain,c.email''',args)
        title=self.toolbar(self.body)
        self.label(title,f'{"Contact offers" if is_site else "Sites"}  ·  {len(rows)}',15,strong=True).pack(side='left')
        self.btn(title,'Add offer',lambda:self.edit_offer(sid,cid,refresh),True)
        filters=self.toolbar(self.body)
        query,lower,upper=(tk.StringVar() for _ in range(3))
        widgets=[self.control(filters,'Search email' if is_site else 'Search domain',query,None,25)]
        if not is_site:
            widgets.extend([self.control(filters,'Min. AS',lower,None,8),self.control(filters,'Max. AS',upper,None,8)])
        status=self.label(self.body,'')
        status.pack(anchor='w')
        cols=[('email' if is_site else 'domain','Contact email' if is_site else 'Domain',235)]
        if not is_site:
            cols += [('score','Authority',78),('traffic','Traffic',95),('checked','Metrics checked',123)]
        cols += [('guest','Guest post',100),('insertion','Link insertion',105)]
        tree=self.tree(self.body,cols,height=5 if is_site else 10)
        minima={k:min((r[k] for r in rows if r[k] is not None),default=None) for k in ('guest','insertion')}
        def amount(row,key):
            result=price(row[key])
            if is_site and row[key] is not None and row[key]==minima[key]:
                result+='  ·  Best'
            return result
        def update():
            try:
                bounds=self.score_bounds(lower.get(),upper.get())
            except ValueError as exc:
                status.configure(text=str(exc))
                return
            term=query.get().strip().casefold()
            entries=[]
            for row in rows:
                name=row['email' if is_site else 'domain']
                if term not in name.casefold() or not self.matches_score(row['score'],bounds):
                    continue
                values=[name]
                if not is_site:
                    values += [row['score'] if row['score'] is not None else '—',
                               f"{row['traffic']:,}" if row['traffic'] is not None else '—',row['checked'] or '—']
                values += [amount(row,'guest'),amount(row,'insertion')]
                entries.append((row['contact'] if is_site else row['site'],values))
            self.populate(tree,entries)
            status.configure(text=f'{len(entries):,} of {len(rows):,} records')
        for widget in widgets:
            self.search(widget,update)
        update()
        action=self.toolbar(self.body)
        def edit(other):
            self.edit_offer(sid if is_site else other,other if is_site else cid,refresh,True)
        self.btn(action,'Edit prices',lambda:self.act(tree,edit),True)
        tree.bind('<Double-1>',lambda _:self.act(tree,edit))
        self.btn(action,'View contact' if is_site else 'View site',
                 lambda:self.act(tree,self.contact_detail if is_site else self.site_detail))
        if not is_site:
            self.btn(action,'Edit site metrics',lambda:self.act(tree,lambda other:self.edit_site(other,refresh)))
        self.btn(action,'Remove offer',lambda:self.act(tree,lambda other:self.remove_offer(
            sid if is_site else other,other if is_site else cid,refresh)))

    def remove_offer(self,site,contact,after):
        if messagebox.askyesno('Remove offer','Remove this contact’s offer for this site?',parent=self.root):
            with self.store.write():
                self.store.db.execute('DELETE FROM offers WHERE site=? AND contact=?',(site,contact))
            after()

    def contacts(self):
        bar=self.page('Contacts','Contacts','Find a contact and see their sites and current prices.')
        self.btn(bar,'Add contact',lambda:self.edit_contact(None,self.contacts),True)
        self.btn(bar,'Paste sites',self.paste)
        filters=self.toolbar(self.body)
        var=tk.StringVar()
        entry=self.control(filters,'Search name or email',var)
        tree=self.tree(self.body,[('email','Email',230),('name','Name',190),('sites','Sites',75),('missing','Sites with a price missing',180)])
        def refresh():
            term=var.get().strip().lower()
            rows=self.store.query('''SELECT c.*,COUNT(o.site) sites, SUM(CASE WHEN o.site IS NOT NULL AND
                (o.guest IS NULL OR o.insertion IS NULL) THEN 1 ELSE 0 END) missing
                FROM contacts c LEFT JOIN offers o ON o.contact=c.id GROUP BY c.id ORDER BY c.email''')
            self.populate(tree,[(r['id'],[r['email'],r['name'],r['sites'],r['missing']]) for r in rows
                                if term in (r['email']+' '+r['name']).lower()])
        self.search(entry,refresh)
        tree.bind('<Double-1>',lambda _:self.act(tree,self.contact_detail))
        self.btn(self.toolbar(self.body),'View contact',lambda:self.act(tree,self.contact_detail),True)
        refresh()

    def edit_contact(self,cid,after):
        r=self.record('contacts',cid) if cid else dict(email='',name='')
        def save(mail,name):
            mail=email(mail)
            with self.store.write():
                if cid is None:
                    self.store.db.execute('INSERT INTO contacts(email,name) VALUES (?,?)',(mail,name.strip()))
                else:
                    self.store.db.execute('UPDATE contacts SET email=?,name=? WHERE id=?',(mail,name.strip(),cid))
            after()
        self.form('Edit contact' if cid else 'Add contact',[('Email',r['email']),('Name',r['name'])],save)

    def contact_detail(self,cid):
        r=self.record('contacts',cid)
        bar=self.page('Contacts',r['name'] or r['email'],'Review this contact’s sites, metrics and quotes.')
        refresh=lambda:self.contact_detail(cid)
        self.btn(bar,'Paste sites',lambda:self.paste(cid),True)
        self.btn(bar,'Edit contact',lambda:self.edit_contact(cid,refresh))
        self.btn(bar,'Copy email',lambda:self.copy(r['email']))
        self.btn(bar,'Back to contacts',self.contacts)
        contact_info=self.toolbar(self.body)
        self.label(contact_info,r['email'],11,strong=True).pack(side='left')
        self.btn(contact_info,'⧉',lambda:self.copy(r['email']),side='left')
        self.offer_table(cid=cid)

    def copy(self,value):
        self.root.clipboard_clear()
        self.root.clipboard_append(value)

    def posts(self):
        self.page('Published posts','Published posts','Find guest post URLs across all domains.')
        self.post_table()

    def post_table(self,sid=None):
        after=self.posts if sid is None else lambda:self.site_detail(sid)
        bar=self.toolbar(self.body)
        self.label(bar,'Published guest posts',15,strong=True).pack(side='left')
        self.btn(bar,'Add post URL',lambda:self.edit_post(None,sid,after),True)
        var,lower,upper=(tk.StringVar() for _ in range(3))
        widgets=[]
        if sid is None:
            filters=self.toolbar(self.body)
            widgets=[self.control(filters,'Search URL or domain',var),self.control(filters,'Min. AS',lower,None,8),
                     self.control(filters,'Max. AS',upper,None,8)]
        status=self.label(self.body,'')
        status.pack(anchor='w')
        columns=[('domain','Domain',150),('url','Published URL',350),('date','Published on',105),
                 ('paid','Paid (USD)',90),('links','Backlinks',75)]
        if sid is None:
            columns.insert(2,('score','Authority',80))
        tree=self.tree(self.body,columns,height=4 if sid else 10)
        def refresh():
            term=var.get().strip().lower()
            try:
                bounds=self.score_bounds(lower.get(),upper.get())
            except ValueError as exc:
                status.configure(text=str(exc))
                return
            rows=self.store.query("""SELECT p.*,s.domain,s.score,
                (SELECT COUNT(*) FROM post_links l WHERE l.post=p.id) link_count
                FROM posts p JOIN sites s ON p.site=s.id
                WHERE (? IS NULL OR p.site=?) ORDER BY p.published DESC,p.id DESC""",(sid,sid))
            entries=[]
            for r in rows:
                if term not in (r['url']+' '+r['domain']).lower() or not self.matches_score(r['score'],bounds):
                    continue
                values=[r['domain'],r['url']]
                if sid is None:
                    values.append(r['score'] if r['score'] is not None else '—')
                values.extend([r['published'] or '—',price(r['paid_price']),r['link_count']])
                entries.append((r['id'],values))
            self.populate(tree,entries)
            status.configure(text=f'{len(entries):,} published URLs')
        for widget in widgets:
            self.search(widget,refresh)
        def open_post(pid):
            webbrowser.open(self.record('posts',pid)['url'])
        tree.bind('<Double-1>',lambda _:self.act(tree,open_post))
        actions=self.toolbar(self.body)
        self.btn(actions,'Open URL',lambda:self.act(tree,open_post))
        self.btn(actions,'Copy URL',lambda:self.act(tree,lambda pid:self.copy(self.record('posts',pid)['url'])))
        self.btn(actions,'Edit post & backlinks',lambda:self.act(tree,lambda pid:self.edit_post(pid,sid,after)),True)
        self.btn(actions,'Remove post',lambda:self.act(tree,lambda pid:self.remove_post(pid,after)))
        refresh()

    def edit_post(self,pid,sid,after):
        row=self.record('posts',pid) if pid else dict(url='',published=None,paid_price=None)
        dialog=tk.Toplevel(self.root)
        dialog.title('Edit published post' if pid else 'Add published post')
        dialog.configure(bg=BG)
        dialog.geometry('900x640')
        dialog.minsize(720,500)
        dialog.transient(self.root)
        dialog.grab_set()
        frame=tk.Frame(dialog,bg=BG,padx=22,pady=18)
        frame.pack(fill='both',expand=True)
        self.label(frame,'Published post',17,strong=True).pack(anchor='w',pady=(0,8))
        url=tk.StringVar(value=row['url'])
        published=tk.StringVar(value=clean(row['published']))
        paid=tk.StringVar(value=DecimalPrice(row['paid_price']))
        self.control(self.toolbar(frame),'Published URL',url).focus_set()
        fields=self.toolbar(frame)
        self.control(fields,'Published on (YYYY-MM-DD)',published)
        self.control(fields,'Final purchase price (USD)',paid)
        self.label(frame,'Backlinks',15,strong=True).pack(anchor='w',pady=(8,3))
        self.label(frame,'Add as many anchor texts and target URLs as needed.').pack(anchor='w',pady=(0,8))
        container=tk.Frame(frame,bg=PAPER,highlightthickness=1,highlightbackground='#e4e7ec')
        container.pack(fill='both',expand=True)
        canvas=tk.Canvas(container,bg=PAPER,highlightthickness=0)
        scrollbar=ttk.Scrollbar(container,orient='vertical',command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side='right',fill='y')
        canvas.pack(side='left',fill='both',expand=True)
        rows=tk.Frame(canvas,bg=PAPER,padx=10,pady=8)
        window=canvas.create_window((0,0),window=rows,anchor='nw')
        rows.bind('<Configure>',lambda _:canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>',lambda event:canvas.itemconfigure(window,width=event.width))
        pairs=[]
        def add_link(anchor='',target=''):
            line=tk.Frame(rows,bg=PAPER)
            line.pack(fill='x',pady=5)
            a,t=tk.StringVar(value=anchor),tk.StringVar(value=target)
            pair=(a,t,line)
            pairs.append(pair)
            def remove():
                pairs.remove(pair)
                line.destroy()
            self.btn(line,'Remove',remove)
            self.control(line,'Anchor text',a,None,22)
            self.control(line,'Target URL',t,None,42)
            canvas.update_idletasks()
            canvas.yview_moveto(1)
        for link in self.store.post_links(pid) if pid else []:
            add_link(link['anchor'],link['target_url'])
        if not pairs:
            add_link()
        add_bar=self.toolbar(frame)
        self.btn(add_bar,'+ Add backlink',add_link,side='left')
        buttons=self.toolbar(frame)
        def submit():
            try:
                if not clean(url.get()):
                    raise ValueError('Enter the published URL.')
                self.store.save_post(pid,url.get(),published.get(),paid.get(),
                                     [(a.get(),t.get()) for a,t,_ in pairs],sid)
            except (ValueError,sqlite3.Error,UnicodeError) as exc:
                messagebox.showerror('Could not save',str(exc),parent=dialog)
                return
            dialog.destroy()
            after()
        self.btn(buttons,'Save post',submit,True)
        self.btn(buttons,'Cancel',dialog.destroy)
        dialog.bind('<Escape>',lambda _:dialog.destroy())

    def remove_post(self,pid,after):
        if messagebox.askyesno('Remove post','Remove this URL from publication history?',parent=self.root):
            with self.store.write():
                self.store.db.execute('DELETE FROM posts WHERE id=?',(pid,))
            after()

    def paste(self,cid=None):
        bar=self.page('Paste sites','Paste sites','Add a list from an email. Paste one site per line.')
        if cid:
            self.btn(bar,'Back to contact',lambda:self.contact_detail(cid))
        mail=tk.StringVar(value=self.record('contacts',cid)['email'] if cid else '')
        self.control(self.toolbar(self.body),'Contact email',mail)
        self.label(self.body,'Site domains or URLs',strong=True).pack(anchor='w',pady=(4,5))
        content=tk.Text(self.body,height=12,wrap='none',bg=PAPER,fg=INK,padx=10,pady=8,
                        relief='flat',highlightthickness=1,highlightbackground='#e4e7ec')
        content.pack(fill='both',expand=True,pady=(0,12))
        self.label(self.body,'You can enter metrics and prices later from Sites or Contacts.').pack(anchor='w')
        def preview():
            try:
                contact=email(mail.get())
            except ValueError as exc:
                messagebox.showerror('Contact email',str(exc),parent=self.root)
                return
            parsed={}
            issues=[]
            for i,line in enumerate(content.get('1.0','end-1c').splitlines(),1):
                line=line.strip()
                if not line:
                    continue
                try:
                    domain=address(line)[0]
                    parsed[domain]=('site',(domain,contact,None,None,None,None,None))
                except (ValueError,UnicodeError) as exc:
                    issues.append(f'Line {i}: {exc}')
            self.preview(list(parsed.values()),issues,
                         lambda:self.contact_detail(self.store.query('SELECT id FROM contacts WHERE email=?',(contact,))[0][0]),
                         allow_replace=False)
        self.btn(self.toolbar(self.body),'Preview list',preview,True)

    def import_file(self):
        bar=self.page('Import files','Import spreadsheets','Select a CSV or XLSX file, map its columns, and review the rows before importing.')
        loaded={}
        mode=tk.StringVar(value='Publisher offers')
        sheet=tk.StringVar()
        heading=tk.StringVar(value='1')
        layout=self.toolbar(self.body)
        left=tk.Frame(layout,bg=BG)
        left.pack(side='left',fill='both',expand=True,padx=(0,12))
        summary=tk.Frame(layout,bg=PAPER,padx=16,pady=16,highlightthickness=1,highlightbackground='#e4e7ec')
        summary.pack(side='right',anchor='n',fill='x')
        self.label(summary,'Review import',14,bg=PAPER,strong=True).pack(anchor='w')
        review_status=self.label(summary,'Select a file and map its columns.',bg=PAPER)
        review_status.pack(anchor='w',pady=(10,8))
        self.btn(summary,'Preview import',lambda:review(),True)
        source_card=tk.Frame(left,bg=PAPER,padx=14,pady=12,highlightthickness=1,highlightbackground='#e4e7ec')
        source_card.pack(fill='x',pady=(0,14))
        source_title=tk.Frame(source_card,bg=PAPER)
        source_title.pack(fill='x')
        self.label(source_title,'Source files',14,bg=PAPER,strong=True).pack(side='left')
        self.btn(source_title,'Choose file',lambda:choose(),True)
        source=self.toolbar(source_card)
        self.control(source,'Import type',mode,('Publisher offers','Published posts'))
        sheet_box=self.control(source,'Sheet',sheet,('',))
        head_box=self.control(source,'Header row number',heading,None,9)
        file_label=self.label(source_card,'Choose a CSV or Excel workbook.',bg=PAPER)
        file_label.pack(anchor='w',pady=(0,8))
        match_card=tk.Frame(left,bg=PAPER,padx=14,pady=12,highlightthickness=1,highlightbackground='#e4e7ec')
        match_card.pack(fill='x')
        self.label(match_card,'Match columns',14,bg=PAPER,strong=True).pack(anchor='w',pady=(0,10))
        panel=tk.Frame(match_card,bg=PAPER)
        panel.pack(fill='x')
        traffic_unit=tk.StringVar(value='Actual count (4600)')
        traffic_options=('Actual count (4600)','Thousands (4.6 = 4600)')
        mapping={}
        site_fields=[('Domain',('website','domain','site','url','websiteurl')),('Contact email',('email','contactemail','mail')),
                     ('Authority Score',('as','authorityscore','semrushas')),('Organic traffic',('organictraffic','traffic','totaltraffic')),
                     ('Metrics checked',('metricschecked','lastupdated','metricsupdated','datechecked')),
                     ('Guest post price',('guestpostprice','guestpost','gpprice','gp')),
                     ('Link insertion price',('linkinsertionprice','linkinsertion','liprice','li'))]
        post_fields=[('Published URL',('url','publishedurl','liveurl','live link','posturl','link')),
                     ('Published on',('publisheddate','publishedon','date'))]
        def norm(value):
            return ''.join(ch for ch in value.lower() if ch.isalnum())
        def rebuild(*_):
            for widget in panel.winfo_children():
                widget.destroy()
            mapping.clear()
            rows=loaded.get(sheet.get(),[])
            if not rows:
                return
            try:
                offset=int(heading.get())-1
                if offset<0:
                    raise ValueError
                headers=rows[offset]
            except (ValueError,IndexError):
                self.label(panel,'Enter a valid header row number.').pack(anchor='w')
                return
            options=[f'{i+1}: {clean(v) or "(blank)"}' for i,v in enumerate(headers)]
            fields=site_fields if mode.get()=='Publisher offers' else post_fields
            group=None
            for i,(label,aliases) in enumerate(fields):
                if i%2==0:
                    group=self.toolbar(panel)
                match=next((options[j] for j,v in enumerate(headers) if norm(clean(v)) in {norm(a) for a in aliases}),'')
                var=tk.StringVar(value=match)
                mapping[label]=var
                self.control(group,label,var,('',*options))
            if mode.get()=='Publisher offers':
                self.control(self.toolbar(panel),'Organic traffic unit',traffic_unit,traffic_options,26)
        def choose():
            path=filedialog.askopenfilename(parent=self.root,filetypes=[('Spreadsheets','*.csv *.xlsx'),('CSV','*.csv'),('Excel','*.xlsx')])
            if not path:
                return
            try:
                new=workbook(path)
            except Exception as exc:
                messagebox.showerror('Could not read file',str(exc),parent=self.root)
                return
            loaded.clear()
            loaded.update(new)
            sheet_box.configure(values=list(loaded))
            sheet.set(next(iter(loaded),''))
            file_label.configure(text=Path(path).name)
            rebuild()
        mode.trace_add('write',rebuild)
        sheet_box.bind('<<ComboboxSelected>>',rebuild)
        head_box.bind('<KeyRelease>',rebuild)
        def review():
            is_site=mode.get()=='Publisher offers'
            required='Domain' if is_site else 'Published URL'
            if required not in mapping or not mapping[required].get():
                messagebox.showerror('Column mapping',f'Map the {required} column.',parent=self.root)
                return
            indices={key:int(v.get().split(':',1)[0])-1 for key,v in mapping.items() if v.get()}
            if len(set(indices.values()))!=len(indices):
                messagebox.showerror('Column mapping','Assign each source column to only one field.',parent=self.root)
                return
            records=loaded[sheet.get()]
            offset=int(heading.get())
            headers=records[offset-1]
            parsed,issues=parse_import(records,offset,headers,indices,is_site,sheet.get(),
                                       traffic_in_thousands=traffic_unit.get()==traffic_options[1])
            review_status.configure(text=f'{len(parsed):,} valid rows / {len(issues):,} skipped')
            self.preview(parsed,issues,self.sites if is_site else self.posts)
        footer=self.toolbar(self.body)
        self.btn(footer,'Preview import',review,True,side='left')
        self.btn(footer,'Cancel',self.sites,side='left')

    def preview(self,rows,issues,after,allow_replace=True):
        dialog=tk.Toplevel(self.root)
        dialog.title('Review records')
        dialog.geometry('820x540')
        dialog.configure(bg=BG)
        dialog.transient(self.root)
        dialog.grab_set()
        frame=tk.Frame(dialog,bg=BG,padx=18,pady=15)
        frame.pack(fill='both',expand=True)
        domains=len({values[0] for _,values in rows})
        self.label(frame,f'{len(rows):,} valid rows  ·  {domains:,} domains  ·  {len(issues):,} rows skipped',15,strong=True).pack(anchor='w',pady=(0,10))
        tree=self.tree(frame,[('domain','Domain',160),('email','Contact email',210),('detail','URL / issue',360),('values','Imported values',215)],height=8)
        entries=[]
        for i,(kind,values) in enumerate(rows):
            if kind=='post':
                display=(values[0],'',values[1],values[2] or '')
            else:
                domain,mail,score,traffic,checked,guest,insertion=values
                display=(domain,mail or '—','',f'AS {score if score is not None else "—"}  ·  Traffic {traffic if traffic is not None else "—"}  ·  {price(guest)} / {price(insertion)}')
            entries.append((i,display))
        entries.extend((len(rows)+i,('','','Skipped',issue)) for i,issue in enumerate(issues))
        self.populate(tree,entries)
        if issues:
            details=tk.Text(frame,height=5,wrap='word',bg=PAPER,fg=INK)
            details.pack(fill='x',pady=(0,8))
            details.insert('1.0','\n\n'.join(issues))
            details.configure(state='disabled')
            self.btn(self.toolbar(frame),'Copy full error report',lambda:self.copy('\n'.join(issues)),side='left')
        replace=tk.BooleanVar(value=False)
        if allow_replace:
            self.label(frame,'Existing values are kept by default. Blank cells never erase saved values.').pack(anchor='w')
            tk.Checkbutton(frame,text='Overwrite existing values with non-empty imported values',
                           variable=replace,bg=BG,activebackground=BG).pack(anchor='w',pady=3)
        else:
            self.label(frame,'Existing offers keep their prices. Repeated domains are merged.').pack(anchor='w')
        buttons=self.toolbar(frame)
        self.btn(buttons,'Cancel',dialog.destroy)
        def apply():
            try:
                self.store.merge(rows,replace.get())
            except (sqlite3.Error,ValueError) as exc:
                messagebox.showerror('Import failed',str(exc),parent=dialog)
                return
            dialog.destroy()
            after()
            messagebox.showinfo('Import complete',f'Processed {len(rows):,} valid rows. Skipped {len(issues):,}.',parent=self.root)
        button=self.btn(buttons,'Import valid rows',apply,True)
        if not rows:
            button.configure(state='disabled')

def DecimalPrice(value):
    return '' if value is None else price(value).removeprefix('$').replace(',','')

def main():
    if os.name=='nt':
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except (AttributeError,OSError):
            pass
    root=tk.Tk()
    try:
        folder=BASE/'data'
        folder.mkdir(exist_ok=True)
        store=Store(folder/'partnerships.sqlite3')
    except (OSError,sqlite3.Error) as exc:
        root.withdraw()
        messagebox.showerror('Could not open database',f'Extract the full folder to a writable drive.\n\n{exc}',parent=root)
        root.destroy()
        return
    root.report_callback_exception=lambda exc,value,trace:messagebox.showerror('Unexpected error',str(value),parent=root)
    App(root,store)
    root.mainloop()
    store.db.close()

if __name__=='__main__':
    main()

"""A tiny invented example for practicing SQL. Not used for the UCI report."""
from pathlib import Path
import sqlite3

db=sqlite3.connect(':memory:')
db.execute('CREATE TABLE lines (month TEXT, invoice TEXT, qty INTEGER, price_m INTEGER, country TEXT)')
uk='United Kingdom'
# month / invoice / quantity / price in 0.001 GBP / country
rows=[('2011-10','A',2,10000,uk),('2011-10','A',1,5000,uk),
      ('2011-10','B',1,15000,uk),('2011-10','CA',1,10000,uk),
      ('2011-10','E',-1,10000,uk),('2011-10','F',1,0,uk),
      ('2011-10','G',1,12000,'France'),('2011-12','H',1,30000,uk),
      ('2011-11','I',2,20000,uk),('2011-11','J',1,18000,uk),
      ('2011-11','K',1,8000,uk)]
db.executemany('INSERT INTO lines VALUES(?,?,?,?,?)',rows)
db.executescript(Path(__file__).with_name('analysis.sql').read_text(encoding='utf-8'))
q='SELECT month,n_orders,sales_m/1000.0,aov_m/1000.0 FROM monthly ORDER BY month'
actual=db.execute(q).fetchall()
assert actual==[('2011-10',2,40.0,20.0),('2011-11',3,66.0,22.0)]
assert db.execute('SELECT trimmed_m FROM comparison ORDER BY month').fetchall()==[(15000,),(26000,)]
print('month | orders | gross GBP | average GBP')
for row in actual:print(*row,sep=' | ')
print('Demo checks passed.')
db.close()

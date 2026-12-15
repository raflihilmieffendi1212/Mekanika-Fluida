from pathlib import Path
import matplotlib.pyplot as plt
from matplotlib.patches import Circle, Rectangle, Polygon, FancyArrowPatch
import numpy as np
OUT=Path(__file__).resolve().parents[1]/'hasil'/'grafik'
OUT.mkdir(parents=True,exist_ok=True)

# Spiderwheel schematic
fig,ax=plt.subplots(figsize=(8,4.5))
ax.set_aspect('equal'); ax.axis('off')
# ramp
ax.plot([0.5,7.2],[0.5,2.4],lw=3)
ax.plot([0.5,0.5],[0.5,3.0],lw=1.5)
ax.plot([0.5,7.2],[0.5,0.5],lw=1.5)
# wheel at x 2.5, center on ramp
cx,cy=2.65,1.11
ax.add_patch(Circle((cx,cy),0.72,fill=False,lw=2))
ax.add_patch(Circle((cx,cy),0.18,fill=False,lw=2))
for ang in np.deg2rad([0,45,90,135,180,225,270,315]):
    x2=cx+0.62*np.cos(ang); y2=cy+0.62*np.sin(ang)
    ax.plot([cx,x2],[cy,y2],lw=1.2)
    ax.add_patch(Circle((x2,y2),0.07,fill=True))
# arrows and labels
ax.add_patch(FancyArrowPatch((3.65,1.42),(5.5,1.95),arrowstyle='->',mutation_scale=16,lw=1.5))
ax.text(4.25,2.05,'Arah gerak menuruni bidang',fontsize=10)
ax.annotate('Massa geser (8 buah)',xy=(3.1,1.55),xytext=(4.2,3.0),arrowprops=dict(arrowstyle='->'),fontsize=10)
ax.annotate('Hub dan poros berlapis karet',xy=(2.65,1.11),xytext=(0.7,3.05),arrowprops=dict(arrowstyle='->'),fontsize=9)
ax.text(0.65,0.72,'Δh = 0,30 m',fontsize=9)
ax.text(5.55,0.65,'Lintasan L = 1,050 m',fontsize=9)
ax.set_xlim(0,7.6); ax.set_ylim(0,3.7)
fig.tight_layout(); fig.savefig(OUT/'diagram_spiderwheel.png',dpi=200,bbox_inches='tight'); plt.close(fig)

# Disk and hanging mass
fig,ax=plt.subplots(figsize=(7.5,4.2)); ax.set_aspect('equal'); ax.axis('off')
ax.add_patch(Circle((2.0,2.1),1.0,fill=False,lw=2.5))
ax.add_patch(Circle((2.0,2.1),0.22,fill=False,lw=2))
ax.text(1.55,2.05,'Piringan',fontsize=11)
# drum/tangent string
ax.add_patch(Circle((2.0,2.1),0.32,fill=False,lw=1.6))
ax.plot([2.31,4.2],[2.35,2.35],lw=1.6)
ax.plot([4.2,4.2],[2.35,0.8],lw=1.6)
ax.add_patch(Rectangle((3.85,0.35),0.7,0.45,fill=False,lw=2))
ax.text(3.93,0.49,'m',fontsize=11)
ax.add_patch(FancyArrowPatch((4.9,1.75),(4.9,0.9),arrowstyle='->',mutation_scale=15,lw=1.5))
ax.text(5.0,1.35,'Gerak turun',fontsize=9)
ax.add_patch(FancyArrowPatch((1.2,3.25),(2.3,3.25),connectionstyle='arc3,rad=-0.5',arrowstyle='->',mutation_scale=14,lw=1.5))
ax.text(0.8,3.55,'ω',fontsize=12)
ax.annotate('Drum r = 0,020 m',xy=(2.26,2.32),xytext=(3.1,3.3),arrowprops=dict(arrowstyle='->'),fontsize=9)
ax.annotate('Torsi gesek τf dan bω',xy=(2.0,2.1),xytext=(0.0,0.5),arrowprops=dict(arrowstyle='->'),fontsize=9)
ax.set_xlim(-0.2,5.8); ax.set_ylim(0,4)
fig.tight_layout(); fig.savefig(OUT/'diagram_piringan_katrol.png',dpi=200,bbox_inches='tight'); plt.close(fig)

# Tank draining
fig,ax=plt.subplots(figsize=(5.2,5.1)); ax.axis('off')
ax.add_patch(Rectangle((1.3,1.0),2.0,3.2,fill=False,lw=2.2))
ax.add_patch(Rectangle((1.32,1.02),1.96,2.45,fill=True,alpha=0.18))
ax.plot([1.3,3.3],[3.45,3.45],linestyle='--',lw=1.2)
ax.add_patch(Rectangle((3.28,1.05),0.8,0.18,fill=False,lw=1.5))
ax.add_patch(FancyArrowPatch((4.1,1.1),(4.9,1.1),arrowstyle='->',mutation_scale=16,lw=1.6))
ax.text(4.25,1.32,'Q(t)',fontsize=11)
ax.annotate('h(t)',xy=(1.0,2.2),xytext=(0.35,2.4),arrowprops=dict(arrowstyle='<->'),fontsize=11)
ax.annotate('Muka air',xy=(2.4,3.45),xytext=(3.6,3.7),arrowprops=dict(arrowstyle='->'),fontsize=9)
ax.text(1.6,0.5,'Outlet tajam: d = 50 mm',fontsize=9)
ax.text(1.6,4.35,'Tangki silinder: D = 1,0 m',fontsize=10)
ax.text(1.6,3.1,'Air',fontsize=10)
ax.set_xlim(0,5.2); ax.set_ylim(0,5)
fig.tight_layout(); fig.savefig(OUT/'diagram_tangki_dikuras.png',dpi=200,bbox_inches='tight'); plt.close(fig)

# Falling ball viscometer
fig,ax=plt.subplots(figsize=(5.0,5.0)); ax.set_aspect('equal'); ax.axis('off')
ax.add_patch(Rectangle((1.25,0.6),2.0,3.9,fill=False,lw=2.2))
ax.add_patch(Rectangle((1.28,0.64),1.94,3.82,fill=True,alpha=0.15))
ax.add_patch(Circle((2.25,2.55),0.18,fill=False,lw=2))
ax.add_patch(FancyArrowPatch((2.25,3.0),(2.25,2.0),arrowstyle='->',mutation_scale=15,lw=1.5))
ax.plot([1.25,3.25],[1.25,1.25],linestyle='--',lw=1.2)
ax.plot([1.25,3.25],[3.85,3.85],linestyle='--',lw=1.2)
ax.annotate('Jarak ukur L = 0,20 m',xy=(3.3,2.55),xytext=(3.7,2.5),arrowprops=dict(arrowstyle='<->'),fontsize=9)
ax.annotate('Bola baja, d = 2 mm',xy=(2.25,2.55),xytext=(0.0,3.3),arrowprops=dict(arrowstyle='->'),fontsize=9)
ax.text(1.5,1.65,'Gliserol',fontsize=10)
ax.text(1.0,4.75,'Tabung transparan D = 50 mm',fontsize=10)
ax.set_xlim(0,5.6); ax.set_ylim(0,5.2)
fig.tight_layout(); fig.savefig(OUT/'diagram_viskometer_bola.png',dpi=200,bbox_inches='tight'); plt.close(fig)

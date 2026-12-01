// Small Word DOM for tests of native editable content, with no third-party dependencies.
export const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
class Node {
    constructor(doc,name,type=1,text=''){this.ownerDocument=doc;this.localName=name;this.nodeType=type;this.namespaceURI=W;this.childNodes=[];this.attrs={};this.data=text;}
    get children(){return this.childNodes.filter(n=>n.nodeType===1);}
    get firstChild(){return this.childNodes[0]||null;}
    get textContent(){return this.nodeType===3?this.data:this.childNodes.map(n=>n.textContent).join('');}
    set textContent(text){this.replaceChildren(new Node(this.ownerDocument,'',3,String(text)));}
    appendChild(n){n.remove();n.parentNode=this;this.childNodes.push(n);return n;}
    append(...items){items.forEach(n=>this.appendChild(n));}
    insertBefore(n,ref){if(!ref)return this.appendChild(n);n.remove();n.parentNode=this;this.childNodes.splice(this.childNodes.indexOf(ref),0,n);return n;}
    replaceChildren(...items){this.childNodes.forEach(n=>n.parentNode=null);this.childNodes=[];this.append(...items);}
    remove(){if(this.parentNode){this.parentNode.childNodes=this.parentNode.childNodes.filter(n=>n!==this);this.parentNode=null;}}
    getElementsByTagNameNS(ns,name){return this.children.flatMap(n=>[...(n.localName===name&&(ns==='*'||ns===n.namespaceURI)?[n]:[]),...n.getElementsByTagNameNS(ns,name)]);}
    setAttributeNS(ns,key,value){this.attrs[key.split(':').at(-1)]=String(value);}
    getAttributeNS(ns,key){return this.attrs[key]??null;}
    cloneNode(deep=true){const n=new Node(this.ownerDocument,this.localName,this.nodeType,this.data);n.attrs={...this.attrs};if(deep)this.childNodes.forEach(c=>n.appendChild(c.cloneNode(true)));return n;}
}
export const doc={createElementNS(ns,name){const n=new Node(doc,name.split(':').at(-1));n.namespaceURI=ns;return n;}};
export function paragraph(text){const p=doc.createElementNS(W,'w:p'),pr=doc.createElementNS(W,'w:pPr'),r=doc.createElementNS(W,'w:r'),t=doc.createElementNS(W,'w:t');t.textContent=text;r.appendChild(t);p.append(pr,r);return p;}

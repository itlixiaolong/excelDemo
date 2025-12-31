function generateData() {
    const ngArr = []
    const okArr = []
    $('.radioItem').each(function () {
        const itemObj={
            canvasDom:'', //canvas的dom,方便后面生成base64
            type:'ok' ,//图片真值
            imgName:'', //图片名称
            reason:''
        }
        const isChecked = $(this).get(0).checked
        if(isChecked){
            const canvasId=$(this).attr('canvasid')
            const imgName=$(this).attr('imgname')
            itemObj.canvasDom=canvasId
            itemObj.imgName=imgName
            const rowId=$(this).attr('rowData')
            $(`.resonRadio${rowId}`).each(function(){
                const isChecked = $(this).get(0).checked
                if(isChecked){
                    itemObj.reason=$(this).val()
                }
            })
            if($(this).val().includes('OK')){
                itemObj.id=Date.now()+''
                okArr.push(itemObj)
            }else if($(this).val().includes('NG')){
                itemObj.id=Date.now()+''
                ngArr.push(itemObj)
            }
        }
      
    }
    )
    console.log(okArr);
    console.log(ngArr);
    return [okArr,ngArr]
        

}
function transformData(data){
    const result=[]
    const baseArr=[]
    data.forEach((item,index)=>{
        const dom=document.getElementById(item.canvasDom)
        const base64Data=dom.toDataURL()
        const labelsStr=dom.getAttribute('labels')
        const labelsArr=labelsStr.split(',').filter(item=>!!item)
        labelsArr.forEach(label=>{
            result.push({
                ...item,
                label,
                b:'1',
                c:'23',
                e:'34',
                h:'55',
                g:'66',
            })
            baseArr.push({
                id:item.id,
                base64Data,
            })
        })
    })
    const b=baseArr.map((item,index)=>({
        ...item,
        col:7.5,
        row:1.5+index

    }))
    return [result,b]
}
function createSheet(sheet,rowData,workbook){
    const [data,baseArr]=transformData(rowData)
    sheet.columns = [
        { header: '缺陷', key: 'label', width: 20 },
      { header: '数量', key: 'b', width: 20 },
      { header: '占比', key: 'c', width: 20 },
      { header: '归因', key: 'reason', width: 20 },
      { header: '数量', key: 'e', width: 20 },
      { header: '占比', key: 'h', width: 20 },
      { header: '图品名', key: 'imgName', width: 20 },
      { header: '示例图', key: 'g', width: 200 },
    ];
    sheet.addRows(data);
    for(let i=2;i<data.length;i++){
        const rows = sheet.getRow(i)
        rows.height = 100;
    }
    baseArr.forEach(({id,base64Data,row,col})=>{
        console.table({
            row,
            col
        });
      const imgId= workbook.addImage({
            base64: base64Data,
            extension: 'png',
          });
          sheet.addImage(imgId, {
            tl: {col: 7.5, row: row},
            ext: { width: 100, height: 100 },
          });
    })
}
//导出报告
const excelExport = async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'Me';
    workbook.lastModifiedBy = 'Her';
    workbook.created = new Date(1985, 8, 30);
    workbook.modified = new Date();
    workbook.lastPrinted = new Date(2016, 9, 27);

    const worksheet = workbook.addWorksheet('OK');
    const worksheet2 = workbook.addWorksheet('NG');
    const [okArr,ngArr]=generateData()
    createSheet(worksheet,okArr,workbook)
    createSheet(worksheet2,ngArr,workbook)
    const fileName = 'qqq';
    workbook.xlsx.writeBuffer().then((buffer) => {
      window.saveAs(
        new Blob([buffer], { type: 'application/octet-stream' }),
        `${fileName || 'excel'}.xlsx`
      );
    });
  };
$('.export_box').on('click', () => {
    excelExport()
})
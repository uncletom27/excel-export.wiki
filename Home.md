
源码
git ：ssh://git@git.sankuai.com/~xujia06/show-settlement.git
maven：
<dependency>
 <groupId>com.meituan.show</groupId>
 <artifactId>show-settlement-export</artifactId>
 <version>0.0.1-SNAPSHOT</version>
</dependency>
特点
已处理数据及时输出
该导出工具采用流式输出接口，可以像导出csv格式文件一样，逐行写入数据，并及时将数据写入压缩流，数据在压缩流中短暂停留后便会被写入输出流。这样可避免web系统导表时的响应超时问题。
内存消耗少 :
文件内容被及时写入输出流，故消耗内存很小。
无第三方依赖
该工具只用于导出数据时生成excel文件，提供了有限的操作接口。不依赖第三方类库，经调研第三方类库通常不能同时满足前面两个特点，这也是开发该工具的原因。
缺点
生成的文件较大
由于对excel文件中的字符串类型的数据没有采用sharedStrings存储方式，所有生成的文件大小较大
可能存在兼容性问题
生成的是.xlsx文件。
对excel文件结构中sheet.xml的内容进行了微调（删除了文件开头记录单元格范围和当前活动单元格的两个标签），不知道对widows 后续版本和第三方解析工具是否有影响。目前在xp中用office和mac版excel中测试没有问题。
打印没试过，不知道会不会有问题。
测试
代码
public class Test {

    public static void main(String[] args) throws IOException {

        Server server = new Server();

        server.start();

        Socket s = new Socket("localhost", 8090);

        OutputStream fos = s.getOutputStream();

        Excel exel = Excel.newInstance(fos);

        exel.beginNewSheet("表");

        exel.addTitle(TestModel.class);

        for (int i = 0; i < 1000000000; i++) {

            TestModel t = new TestModel();

            exel.addRow(t);

        }

        exel.endSheet();

        exel.finish();

        s.close();

        System.err.println("finished");

    }
    private static class Server extends Thread {
        @Override

        public void run() {

            long l = 0;

            ServerSocket ss;

            try (FileOutputStream fos = new FileOutputStream("test.xlsx")){

                ss = new ServerSocket(8090);

                Socket s = ss.accept();

                InputStream inputStream = s.getInputStream();

                byte[] buff = new byte[1024];

                int read = -1;

                while((read = inputStream.read(buff)) != -1){

                    l = l+ read;

                    System.err.println(l);

                    fos.write(buff, 0, read);

                }
            } catch (IOException e) {

                e.printStackTrace();
            }
        }
    }

    private static class TestModel {

        @Cell(order = 1)

        Date d = new Date();

        @Cell(order = 2)

        private String s = "大法师打发是发送到发送到发送到发送到发你好阿萨斯的发送";

        @Cell(order = 2)

        private long l = 123l;

        @Cell(order = 3)

        private boolean b = true;

        @Cell(order = 4)

        private  float f = 123.2f;

        @Cell(order = 4)

        private double dd = 123.2d;
    }

}
内存消耗
徐佳 > 2016/05/04 > Excel 导出工具 > image2016-5-4 16:19:11.png徐佳 > 2016/05/04 > Excel 导出工具 > image2016-5-4 16:19:29.png

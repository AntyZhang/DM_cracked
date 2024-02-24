#大漠只能被32位的python调用，操作系统不用换，64位的操作系统也能安装32位的python


#你的python中需要安装pypiwin32模块，安装命令如下：

#pip install pypiwin32 -i http://pypi.douban.com/simple/ --trusted-host pypi.douban.com


#在本地电脑系统中注册大漠：


#如果你是64位操作系统，需要把dm.dll复制到c:\windows\syswow64

#这个文件夹中

#管理员权限打开cmd，转到syswow64目录下，运行regsvr32 dm.dll，注册成功


#注册过程中如果出现错误，则可能是你之前注册过，
#regsvr32 dm.dll /u
#这个命令可以进行卸载，然后再次尝试

注册

#python调用大漠示例代码：


import win32com.client

dm=win32com.client.Dispatch('dm.dmsoft')#调用大漠插件，获取大漠对象

print(dm.ver())#输出大漠版本号
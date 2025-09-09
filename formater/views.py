from django.shortcuts import render
from django.core.files.storage import FileSystemStorage
from .file_formater import format_file_function
import os

def home(request):
    if request.method == "POST" and request.FILES.get("document"):
        uploaded_file = request.FILES['document']
        type = request.POST.get('format_name')
        fs = FileSystemStorage()
        file_name = fs.save(uploaded_file.name, uploaded_file)
        file_url = fs.url(file_name)
        input_path = fs.path(file_name)
        base, ext = os.path.splitext(file_name)
        output_file_name = base+'_mod'+ext
        output_path = fs.path(output_file_name)
        format_file_function(type, input_path, output_path)
        download_url = fs.url(output_file_name)
        return render(request, 'formater/home.html', {'file_url' : download_url, 'file_name' : file_name})
    return render(request, 'formater/home.html', {})